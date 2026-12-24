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
import type {
  OoxmlPackageModel, OoxmlXmlDocument, OoxmlXmlElement, XlsxCellRangeReference, XlsxCellReference,
  XlsxNamespaceProfile,
} from '@mokrew/document/opc/ooxml/index';
import type { XLSX_CELL_ERROR_CODES } from './cellContent.js';
import type { XLSX_CALENDAR_TYPES, XLSX_DYNAMIC_FILTER_TYPES, XLSX_FILTER_OPERATORS, XLSX_ICON_SET_TYPES } from './filter.js';
import type { inspectXlsxPackage } from './package.js';
import type { XLSX_WEB_SOURCE_TYPES } from './webPublish.js';
import type { parseXlsxWorkbookModel } from './workbookModel.js';
import type { parseXlsxWorksheetModel } from './worksheetModel.js';
import type { XLSX_IGNORED_ERROR_BOOLEAN_FIELDS } from './worksheetReview.js';
import type { XLSX_WORKSHEET_CHILD_ORDER } from './worksheetSchema.js';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

import type { XlsxDurationInput, XlsxLocalDateTime, XlsxTimeOfDayInput } from '@mokrew/xlsx-shared/date-serial';

export type {
  XlsxDateSystem, XlsxDuration, XlsxDurationInput, XlsxLocalDateTime, XlsxSerialDateTime, XlsxTimeOfDay,
  XlsxTimeOfDayInput,
} from '@mokrew/xlsx-shared/date-serial';

export interface XlsxHeaderFooterModel {
  readonly differentOddEven: boolean;
  readonly differentFirst: boolean;
  readonly scaleWithDocument: boolean;
  readonly alignWithMargins: boolean;
  readonly oddHeader?: XlsxHeaderFooterContentModel;
  readonly oddFooter?: XlsxHeaderFooterContentModel;
  readonly evenHeader?: XlsxHeaderFooterContentModel;
  readonly evenFooter?: XlsxHeaderFooterContentModel;
  readonly firstHeader?: XlsxHeaderFooterContentModel;
  readonly firstFooter?: XlsxHeaderFooterContentModel;
}

export interface XlsxHeaderFooterContentModel {
  readonly raw: string;
  readonly sections: readonly XlsxHeaderFooterSectionModel[];
}

export interface XlsxHeaderFooterSectionModel {
  readonly position: XlsxHeaderFooterPosition;
  readonly tokens: readonly XlsxHeaderFooterToken[];
}

export type XlsxHeaderFooterPosition = 'left' | 'center' | 'right';

export type XlsxHeaderFooterToken =
  | Readonly<{ readonly kind: 'text'; readonly text: string }>
  | Readonly<{ readonly kind: 'field'; readonly field: XlsxHeaderFooterField }>
  | Readonly<{ readonly kind: 'pageNumber'; readonly offset: number }>
  | Readonly<{ readonly kind: 'font'; readonly name: string; readonly style: string }>
  | Readonly<{ readonly kind: 'fontSize'; readonly points: number }>
  | Readonly<{ readonly kind: 'color'; readonly color:
      | Readonly<{ readonly kind: 'rgb'; readonly rgb: string }>
      | Readonly<{ readonly kind: 'theme'; readonly theme: string; readonly tint: string }> }>
  | Readonly<{ readonly kind: 'toggle'; readonly formatting: XlsxHeaderFooterFormatting }>
  | Readonly<{ readonly kind: 'unsupportedFormatting'; readonly code: string }>;

export type XlsxHeaderFooterField =
  | 'sheetName' | 'date' | 'fileName' | 'picture' | 'totalPages' | 'time' | 'filePath';

export type XlsxHeaderFooterFormatting =
  | 'bold' | 'doubleUnderline' | 'shadow' | 'italic' | 'outline' | 'strikethrough'
  | 'singleUnderline' | 'superscript' | 'subscript';

export interface XlsxPageBreakCollectionModel {
  readonly count: number;
  readonly manualBreakCount: number;
  readonly breaks: readonly XlsxPageBreakModel[];
}

export interface XlsxPageBreakModel {
  readonly id: string;
  readonly index: number;
  readonly position: number;
  readonly min: number;
  readonly max: number;
  readonly manual: boolean;
  readonly pivotCreated: boolean;
}

export interface XlsxWorksheetProtectionModel {
  readonly verifier?: XlsxPasswordVerifier;
  readonly sheet: boolean;
  readonly objects: boolean;
  readonly scenarios: boolean;
  readonly formatCells: boolean;
  readonly formatColumns: boolean;
  readonly formatRows: boolean;
  readonly insertColumns: boolean;
  readonly insertRows: boolean;
  readonly insertHyperlinks: boolean;
  readonly deleteColumns: boolean;
  readonly deleteRows: boolean;
  readonly selectLockedCells: boolean;
  readonly sort: boolean;
  readonly autoFilter: boolean;
  readonly pivotTables: boolean;
  readonly selectUnlockedCells: boolean;
}

export type XlsxPasswordVerifier =
  | Readonly<{ kind: 'legacy'; hash: string; characterSet?: string }>
  | Readonly<{ kind: 'modern'; algorithm: string; hash: string; salt: string; spinCount: number }>;

export interface XlsxProtectedRangeModel {
  readonly id: string;
  readonly index: number;
  readonly name: string;
  readonly ranges: readonly string[];
  readonly verifier?: XlsxPasswordVerifier;
  readonly securityDescriptors: readonly string[];
}

export interface XlsxScenarioCollectionModel {
  readonly current?: number;
  readonly show?: number;
  readonly summaryRanges: readonly string[];
  readonly items: readonly XlsxScenarioModel[];
}

export interface XlsxScenarioModel {
  readonly id: string;
  readonly index: number;
  readonly name: string;
  readonly locked: boolean;
  readonly hidden: boolean;
  readonly user?: string;
  readonly comment?: string;
  readonly inputs: readonly XlsxScenarioInputModel[];
}

export interface XlsxScenarioInputModel {
  readonly id: string;
  readonly index: number;
  readonly reference: string;
  readonly value: string;
  readonly deleted: boolean;
  readonly undone: boolean;
  readonly numberFormatId?: number;
}

export interface XlsxCellWatchModel {
  readonly id: string;
  readonly index: number;
  readonly reference: string;
}

export interface XlsxIgnoredErrorModel extends Readonly<Record<XlsxIgnoredErrorBooleanField, boolean>> {
  readonly id: string;
  readonly index: number;
  readonly ranges: readonly string[];
}

export type XlsxIgnoredErrorBooleanField = typeof XLSX_IGNORED_ERROR_BOOLEAN_FIELDS[number];

export interface XlsxAutoFilterModel {
  readonly missingReference?:boolean;
  readonly id: string;
  readonly reference?: string;
  readonly columns: readonly XlsxFilterColumnModel[];
  readonly sortState?: XlsxSortStateModel;
}

export interface XlsxFilterColumnModel {
  readonly id: string;
  readonly index: number;
  readonly columnId: number;
  readonly hiddenButton: boolean;
  readonly showButton: boolean;
  readonly criteria?: XlsxFilterCriteria;
}

export type XlsxFilterCriteria =
  | NonNullable<ReturnType<typeof import('./richFilterSort.js').readRichFilter>>
  | Readonly<{ readonly kind: 'values'; readonly missingValues?: boolean; readonly values: readonly (string | undefined)[]; readonly dateGroups: readonly XlsxDateGroupItem[]; readonly blank: boolean; readonly calendarType?: XlsxCalendarType }>
  | Readonly<{ readonly kind: 'custom'; readonly missingValues?: boolean; readonly and: boolean; readonly conditions: readonly Readonly<{ readonly operator: XlsxFilterOperator; readonly value?: string }>[] }>
  | Readonly<{ readonly kind: 'dynamic'; readonly type: XlsxDynamicFilterType; readonly value?: number; readonly valueIso?: string; readonly maximumValue?: number; readonly maximumValueIso?: string }>
  | Readonly<{ readonly kind: 'color'; readonly differentialFormatId?: number; readonly cellColor: boolean }>
  | Readonly<{ readonly kind: 'icon'; readonly iconSet: XlsxIconSetType; readonly iconId?: number }>
  | Readonly<{ readonly kind: 'top10'; readonly top: boolean; readonly percent: boolean; readonly value: number; readonly filterValue?: number }>;

export interface XlsxDateGroupItem {
  readonly year: number;
  readonly month?: number;
  readonly day?: number;
  readonly hour?: number;
  readonly minute?: number;
  readonly second?: number;
  readonly grouping: XlsxDateTimeGrouping;
}

export type XlsxDateTimeGrouping = 'year' | 'month' | 'day' | 'hour' | 'minute' | 'second';

export type XlsxCalendarType = typeof XLSX_CALENDAR_TYPES[number];

export type XlsxFilterOperator = typeof XLSX_FILTER_OPERATORS[number];

export type XlsxDynamicFilterType = typeof XLSX_DYNAMIC_FILTER_TYPES[number];

export type XlsxIconSetType = typeof XLSX_ICON_SET_TYPES[number];

export interface XlsxSortStateModel {
  readonly id: string;
  readonly reference: string;
  readonly columnSort: boolean;
  readonly caseSensitive: boolean;
  readonly sortMethod: XlsxSortMethod;
  readonly conditions: readonly XlsxSortConditionModel[];
  readonly richConditions?: readonly XlsxSortConditionModel[];
}

export type XlsxSortMethod = 'stroke' | 'pinYin' | 'none';

export interface XlsxSortConditionModel {
  readonly extensionNamespace?:string;
  readonly noIcon?:boolean;
  readonly id: string;
  readonly index: number;
  readonly reference: string;
  readonly descending: boolean;
  readonly sortBy: XlsxSortBy;
  readonly customList?: string;
  readonly differentialFormatId?: number;
  readonly iconSet?: XlsxIconSetType;
  readonly iconId?: number;
}

export type XlsxSortBy = 'value' | 'cellColor' | 'fontColor' | 'icon';

export interface XlsxCustomSheetViewModel {
  readonly id: string;
  readonly index: number;
  readonly guid: string;
  readonly zoomToFit?: boolean;
  readonly scale: number;
  readonly colorId?: number;
  readonly showPageBreaks?: boolean;
  readonly showFormulas?: boolean;
  readonly showGridLines?: boolean;
  readonly showRowColumnHeaders?: boolean;
  readonly showOutlineSymbols?: boolean;
  readonly showZeros?: boolean;
  readonly fitToPage?: boolean;
  readonly printArea?: boolean;
  readonly filter?: boolean;
  readonly showAutoFilter?: boolean;
  readonly hiddenRows?: boolean;
  readonly hiddenColumns?: boolean;
  readonly state: 'visible' | 'hidden' | 'veryHidden';
  readonly filterUnique?: boolean;
  readonly view?: XlsxWorksheetViewKind;
  readonly showRuler?: boolean;
  readonly topLeftCell?: string;
  readonly pane?: XlsxWorksheetPaneModel;
  readonly selection?: XlsxWorksheetSelectionModel;
  readonly rowBreaks?: XlsxPageBreakCollectionModel;
  readonly columnBreaks?: XlsxPageBreakCollectionModel;
  readonly pageMargins?: XlsxPageMarginsModel;
  readonly printOptions?: XlsxPrintOptionsModel;
  readonly pageSetup?: XlsxPageSetupModel;
  readonly headerFooter?: XlsxHeaderFooterModel;
  readonly autoFilter?: XlsxAutoFilterModel;
}

export type XlsxWorksheetViewKind = 'normal' | 'pageBreakPreview' | 'pageLayout';

export interface XlsxWorksheetPaneModel {
  readonly xSplit?: number;
  readonly ySplit?: number;
  readonly topLeftCell?: string;
  readonly activePane: XlsxWorksheetPanePosition;
  readonly state: XlsxWorksheetPaneState;
}

export type XlsxWorksheetPanePosition = 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight';

export type XlsxWorksheetPaneState = 'split' | 'frozen' | 'frozenSplit';

export interface XlsxWorksheetSelectionModel {
  readonly pane: XlsxWorksheetPanePosition;
  readonly activeCell: string;
  readonly activeCellId: number;
  readonly ranges: readonly string[];
}

export interface XlsxPageMarginsModel {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
  readonly header: number;
  readonly footer: number;
}

export interface XlsxPrintOptionsModel {
  readonly horizontalCentered: boolean;
  readonly verticalCentered: boolean;
  readonly headings: boolean;
  readonly gridLines: boolean;
  readonly gridLinesSet: boolean;
}

export interface XlsxPageSetupModel {
  readonly paperSize: number;
  readonly paperHeight?: XlsxPositiveUniversalMeasure;
  readonly paperWidth?: XlsxPositiveUniversalMeasure;
  readonly scale?: number;
  readonly firstPageNumber: number;
  readonly fitToWidth?: number;
  readonly fitToHeight?: number;
  readonly pageOrder?: XlsxPageOrder;
  readonly orientation: XlsxPageOrientation;
  readonly usePrinterDefaults: boolean;
  readonly blackAndWhite: boolean;
  readonly draft: boolean;
  readonly cellComments?: XlsxPrintedCellComments;
  readonly useFirstPageNumber: boolean;
  readonly errors?: XlsxPrintErrorHandling;
  readonly horizontalDpi: number;
  readonly verticalDpi: number;
  readonly copies: number;
  readonly printerSettingsRelationshipId?: string;
  readonly printerSettingsPartPath?: string;
}

export interface XlsxPositiveUniversalMeasure {
  readonly value: number;
  readonly unit: XlsxUniversalMeasureUnit;
}

export type XlsxUniversalMeasureUnit = 'mm' | 'cm' | 'in' | 'pt' | 'pc' | 'pi';

export type XlsxPageOrder = 'downThenOver' | 'overThenDown';

export type XlsxPageOrientation = 'default' | 'portrait' | 'landscape';

export type XlsxPrintedCellComments = 'none' | 'asDisplayed' | 'atEnd';

export type XlsxPrintErrorHandling = 'displayed' | 'blank' | 'dash' | 'NA';

export interface XlsxWorksheetCustomPropertyModel {
  readonly id: string;
  readonly index: number;
  readonly name: string;
  readonly relationshipId: string;
  readonly partPath: string;
  readonly contentType: string;
  readonly byteLength: number;
  readonly sha256: string;
  readonly storage: 'opaque-binary' | 'opaque-xml';
  readonly execution: 'inert-never-execute';
}

export interface XlsxCellSmartTagsModel {
  readonly id: string;
  readonly reference: string;
  readonly tags: readonly XlsxCellSmartTagModel[];
}

export interface XlsxCellSmartTagModel {
  readonly id: string;
  readonly index: number;
  readonly typeIndex: number;
  readonly typeId: string;
  readonly deleted: boolean;
  readonly xmlBased: boolean;
  readonly properties: readonly XlsxCellSmartTagPropertyModel[];
}

export interface XlsxCellSmartTagPropertyModel {
  readonly key: string;
  readonly value: string;
}

export interface XlsxWebPublishItemModel {
  readonly id: string;
  readonly index: number;
  readonly idNumber: number;
  readonly divId: string;
  readonly sourceType?: XlsxWebSourceType;
  readonly sourceReference?: string;
  readonly sourceObject?: string;
  readonly destinationFile: string;
  readonly title?: string;
  readonly autoRepublish: boolean;
  readonly publication: 'metadata-only-never-write';
}

export type XlsxWebSourceType = typeof XLSX_WEB_SOURCE_TYPES[number];

export type XlsxCellPresentation = {
  readonly displayValue?: string;
  readonly temporal?: NonNullable<ReturnType<typeof import('./worksheetModel.js').xlsxCellDisplayPresentation>['temporal']>;
  readonly numberFormatEvaluation?: ReturnType<typeof import('./numberFormat.js').evaluateXlsxNumberFormat>;
  readonly effectiveStyleIndex:number;
  readonly styleSource:{kind:string;cell?:number;row?:number;column?:number};
  readonly resolvedStyle: ReturnType<typeof import('./styles.js').resolveXlsxStyle>;
  readonly styleDiagnostic?: {code:string;value?:string|number;styleCount?:number;fallback?:number};
};

type ThreadedReview = ReturnType<typeof import('./threadedComments.js').parseXlsxThreadedReview>;
type AttachmentBinding = Extract<ReturnType<typeof import('./worksheetAttachments.js').bindXlsxWorksheetAttachments>, {embeddedObjects:object}>;
type ParsedDrawing = ReturnType<typeof import('./spreadsheetDrawing.js').parseXlsxWorksheetDrawings>[number];
export type XlsxWorksheetDrawing = ParsedDrawing & {
  readonly tree?: import('./worksheetDrawingSource.js').DrawingSourceTree;
  readonly chartPartPath?: string;
  readonly relationshipId?: string;
  readonly chart?: NonNullable<Extract<ParsedDrawing, {chartPartPath:string}>['chart']> & {pivotSource?:string};
  readonly camera?: ReturnType<typeof import('./cameraDrawing.js').readWorksheetCamera>;
  readonly indirectObject?: boolean;
  readonly lockedCanvas?: boolean;
  readonly external?: boolean;
  readonly textBox?: boolean;
  readonly mimeType?: string;
  readonly attachmentPartPath?: string;
  readonly resourcePartPath?: string;
  readonly control?: import('./worksheetFormControls.js').WorksheetControl;
  readonly attachment?: AttachmentBinding['embeddedObjects'][number];
  readonly resourceDiagnostic?: {code:string;message:string;partPath?:string;relationshipId?:string};
};
export interface XlsxWorksheetModel {
  readonly missingArrays?: readonly string[];
  readonly filterVisibilityDirty?: boolean;
  readonly filterVisibility?: ReturnType<typeof import('../ast/worksheetFilters.js').xlsxFilterVisibility>;
  readonly drawingReferences?: readonly (string|undefined)[];
  readonly persons: ThreadedReview['persons'];
  readonly background?: NonNullable<ReturnType<typeof import('./spreadsheetDrawing.js').readXlsxWorksheetBackground>> & {
    resourceDiagnostic?: {code:string;message:string;relationshipId?:string;partPath?:string};
  };
  readonly standaloneControls?: readonly {id:string;kind:string;name:string;control:import('./worksheetFormControls.js').WorksheetControl}[];
  readonly paperDrawings?: readonly XlsxWorksheetDrawing[];
  readonly id: string;
  readonly sheetId: number;
  readonly name: string;
  readonly partPath: string;
  readonly properties: XlsxWorksheetPropertiesModel;
  readonly dimension?: XlsxWorksheetDimensionModel;
  readonly views: readonly XlsxWorksheetViewModel[];
  readonly format?: XlsxWorksheetFormatModel;
  readonly columnRanges: readonly XlsxWorksheetColumnRangeModel[];
  readonly rows: readonly XlsxWorksheetRowModel[];
  readonly cells: readonly XlsxWorksheetCellModel[];
  readonly mergedRanges: readonly XlsxMergedCellRangeModel[];
  readonly phoneticProperties?: XlsxPhoneticProperties;
  readonly printOptions?: XlsxPrintOptionsModel;
  readonly pageMargins?: XlsxPageMarginsModel;
  readonly pageSetup?: XlsxPageSetupModel;
  readonly headerFooter?: XlsxHeaderFooterModel;
  readonly rowBreaks?: XlsxPageBreakCollectionModel;
  readonly columnBreaks?: XlsxPageBreakCollectionModel;
  readonly protection?: XlsxWorksheetProtectionModel;
  readonly protectedRanges: readonly XlsxProtectedRangeModel[];
  readonly scenarios?: XlsxScenarioCollectionModel;
  readonly cellWatches: readonly XlsxCellWatchModel[];
  readonly ignoredErrors: readonly XlsxIgnoredErrorModel[];
  readonly autoFilter?: XlsxAutoFilterModel;
  readonly sortState?: XlsxSortStateModel;
  readonly customViews: readonly XlsxCustomSheetViewModel[];
  readonly customProperties: readonly XlsxWorksheetCustomPropertyModel[];
  readonly smartTags: readonly XlsxCellSmartTagsModel[];
  readonly webPublishItems: readonly XlsxWebPublishItemModel[];
  readonly extensions: readonly XlsxWorksheetExtensionModel[];
  readonly hyperlinks: readonly XlsxWorksheetHyperlinkModel[];
  readonly commentAuthors: readonly XlsxCommentAuthorModel[];
  readonly comments: readonly XlsxWorksheetCommentModel[];
  readonly commentsPartPath?: string;
  readonly legacyDrawingPartPath?: string;
  readonly dataValidationCollections: Readonly<{
    readonly base?: XlsxDataValidationCollectionModel;
    readonly x14?: XlsxDataValidationCollectionModel;
  }>;
  readonly dataValidations: readonly XlsxDataValidationModel[];
  readonly conditionalFormattings: readonly XlsxConditionalFormattingModel[];
  readonly conditionalFormattingRules: readonly XlsxConditionalFormattingRuleModel[];
  readonly sparklineGroups: readonly XlsxSparklineGroupModel[];
  readonly sparklines: readonly XlsxSparklineModel[];
  readonly children: readonly XlsxWorksheetChildModel[];
  layout: ReturnType<typeof import('./worksheetModel.js').createWorksheetLayout>;
  readonly tables: readonly import('./table.js').WorksheetTable[];
  reviewConversations: ThreadedReview['conversations'];
  cellPresentations: ReadonlyMap<string, XlsxCellPresentation>;
  readonly dataConsolidate?:import('./consolidation.js').DataConsolidation;
  conditionalFormattingExtensionPriorities?: readonly number[];
  threadedComments: ThreadedReview['comments'];
  drawings: readonly XlsxWorksheetDrawing[];
  embeddedObjects?: NonNullable<AttachmentBinding['embeddedObjects']>;
  embeddedDiagnostics?: NonNullable<AttachmentBinding['embeddedDiagnostics']>;
}

export interface XlsxWorksheetPropertiesModel {
  readonly autoPageBreaks?: boolean;
  readonly fitToPage?: boolean;
  summaryBelow?: boolean;
  summaryRight?: boolean;
  readonly syncHorizontal?: boolean;
  readonly syncVertical?: boolean;
  readonly syncReference?: string;
  readonly transitionEvaluation?: boolean;
  readonly transitionEntry?: boolean;
  readonly published?: boolean;
  readonly codeName?: string;
  readonly filterMode?: boolean;
  readonly enableFormatConditionsCalculation?: boolean;
}

export interface XlsxWorksheetDimensionModel {
  readonly reference: string;
  readonly startCell: string;
  readonly endCell: string;
}

export interface XlsxWorksheetViewModel {
  readonly id: string;
  readonly workbookViewId: number;
  readonly windowProtection: boolean;
  readonly showFormulas: boolean;
  readonly showGridLines: boolean;
  readonly showRowColumnHeaders: boolean;
  readonly showZeros: boolean;
  readonly rightToLeft: boolean;
  readonly tabSelected: boolean;
  readonly showRuler: boolean;
  readonly showOutlineSymbols: boolean;
  readonly defaultGridColor: boolean;
  readonly showWhiteSpace: boolean;
  readonly showDataTypeIcons: boolean;
  readonly view: XlsxWorksheetViewKind;
  readonly topLeftCell?: string;
  readonly colorId?: number;
  readonly zoomScale?: number;
  readonly zoomScaleNormal?: number;
  readonly zoomScaleSheetLayoutView?: number;
  readonly zoomScalePageLayoutView?: number;
  readonly pane?: XlsxWorksheetPaneModel;
  readonly selections: readonly XlsxWorksheetSelectionModel[];
}

export interface XlsxWorksheetFormatModel {
  readonly declaredCustomHeight?: boolean;
  readonly baseColumnWidth: number;
  readonly defaultColumnWidth?: number;
  readonly defaultRowHeight?: number;
  readonly customHeight: boolean;
  readonly zeroHeight: boolean;
  readonly thickTop: boolean;
  readonly thickBottom: boolean;
  readonly outlineLevelRow: number;
  readonly outlineLevelColumn: number;
  readonly dyDescent?: number;
}

export interface XlsxWorksheetColumnRangeModel {
  readonly id: string;
  readonly min: number;
  readonly max: number;
  readonly width?: number;
  readonly styleIndex?: number;
  readonly hidden: boolean;
  readonly bestFit: boolean;
  readonly customWidth: boolean;
  readonly phonetic: boolean;
  readonly outlineLevel: number;
  readonly collapsed: boolean;
}

export interface XlsxWorksheetRowModel {
  readonly declaredCustomHeight?: boolean;
  readonly id: string;
  readonly index: number;
  readonly spans: readonly XlsxWorksheetColumnSpanModel[];
  readonly styleIndex?: number;
  readonly customFormat: boolean;
  readonly height?: number;
  readonly hidden: boolean;
  readonly customHeight: boolean;
  readonly outlineLevel: number;
  readonly collapsed: boolean;
  readonly thickTop: boolean;
  readonly thickBottom: boolean;
  readonly phonetic: boolean;
  readonly dyDescent?: number;
}

export interface XlsxWorksheetColumnSpanModel {
  readonly min: number;
  readonly max: number;
}

export interface XlsxWorksheetCellModel {
  readonly id: string;
  readonly reference: string;
  readonly row: number;
  readonly column: number;
  readonly styleIndex?: number;
  readonly cellMetadataIndex?: number;
  readonly valueMetadataIndex?: number;
  readonly metadata?: XlsxResolvedCellMetadataModel;
  readonly phonetic?: boolean;
  readonly storageType?: XlsxCellStorageType;
  readonly content?: XlsxCellContentModel;
  readonly formula?: XlsxCellFormulaModel;
  readonly formulaMembership?: XlsxFormulaMembershipModel;
  readonly styleDiagnostic?: NonNullable<XlsxCellPresentation['styleDiagnostic']>;
  readonly formulaResultSource?: 'calculated'|'edited-cache'|'derived-on-open';
  readonly preserveOnSpillClear?: true;
  readonly opaqueValue?: true;
  displayImage?: import('../compatibility/displayImages.js').DisplayImageBinding;
  missingArray?: true;
}

export interface XlsxResolvedCellMetadataModel {
  readonly cell?: XlsxMetadataBlockModel;
  readonly value?: XlsxMetadataBlockModel;
  readonly richValue?: XlsxRichValueModel;
}

export interface XlsxMetadataBlockModel {
  /** One-based index used by the interoperable cm/vm cell attributes. */
  readonly blockIndex: number;
  readonly records: readonly XlsxMetadataRecordModel[];
}

export interface XlsxMetadataRecordModel {
  readonly typeIndex: number;
  readonly valueIndex: number;
  readonly type: XlsxMetadataTypeModel;
}

export interface XlsxMetadataTypeModel {
  readonly index: number;
  readonly name: string;
  readonly minSupportedVersion: number;
  readonly behaviors: XlsxMetadataBehaviors;
}

export interface XlsxMetadataBehaviors {
  readonly ghostRow: boolean;
  readonly ghostColumn: boolean;
  readonly edit: boolean;
  readonly delete: boolean;
  readonly copy: boolean;
  readonly pasteAll: boolean;
  readonly pasteFormulas: boolean;
  readonly pasteValues: boolean;
  readonly pasteFormats: boolean;
  readonly pasteComments: boolean;
  readonly pasteDataValidation: boolean;
  readonly pasteBorders: boolean;
  readonly pasteColumnWidths: boolean;
  readonly pasteNumberFormats: boolean;
  readonly merge: boolean;
  readonly splitFirst: boolean;
  readonly splitAll: boolean;
  readonly rowColumnShift: boolean;
  readonly clearAll: boolean;
  readonly clearFormats: boolean;
  readonly clearContents: boolean;
  readonly clearComments: boolean;
  readonly assign: boolean;
  readonly coerce: boolean;
  readonly adjust: boolean;
  readonly cellMetadata: boolean;
}

export interface XlsxRichValueModel {
  readonly index: number;
  readonly structureIndex: number;
  readonly type: string;
  readonly unknownType: boolean;
  readonly fallback?: Readonly<{ readonly type: 'number' | 'boolean' | 'error' | 'string'; readonly value: number | boolean | string | Readonly<{ readonly kind: 'error'; readonly code: string }> }>;
  readonly entries: readonly XlsxRichValueEntryModel[];
  readonly displayText?: string;
  readonly icon?: Readonly<{ readonly kind: 'named'; readonly value: string }>;
  webImage?: import('./richImageData.js').RichWebImage;
  localImage?: import('../compatibility/displayImages.js').EmbeddedPicture;
}

export interface XlsxRichValueEntryModel {
  readonly index: number;
  readonly key: string;
  readonly valueType: XlsxRichValueValueType;
  readonly raw: string;
  readonly value: XlsxRichValueScalar;
  readonly visibility: XlsxRichValueVisibility;
}

export type XlsxRichValueValueType =
  | 'number'
  | 'integer'
  | 'boolean'
  | 'error'
  | 'string'
  | 'richValueReference'
  | 'richArrayReference'
  | 'supportingPropertyBagReference';

export type XlsxRichValueScalar =
  | number
  | boolean
  | string
  | Readonly<{ readonly kind: 'error'; readonly code: string }>
  | Readonly<{ readonly kind: 'richValueReference'; readonly index: number }>
  | Readonly<{ readonly kind: 'richArrayReference'; readonly index: number }>
  | Readonly<{ readonly kind: 'supportingPropertyBagReference'; readonly index: number }>;

export interface XlsxRichValueVisibility {
  readonly showInCardView: boolean;
  readonly showInDotNotation: boolean;
  readonly showInAutoComplete: boolean;
  readonly excludeFromFile: boolean;
  readonly excludeFromCalculationComparison: boolean;
}

export type XlsxCellStorageType = 'n' | 's' | 'inlineStr' | 'b' | 'e' | 'str' | 'd';

export type CellText = XlsxRichStringModel | XlsxRichStringEdit & {
  readonly text: string;
  readonly runs?: readonly XlsxRichTextRunEdit[];
  readonly preserveSpace?: boolean;
  readonly direction?: XlsxTextDirection;
  readonly script?: XlsxTextScript;
};

export type XlsxCellContentModel =
  | Readonly<{ kind: 'number'; value: number; lexical?: string; preferredFormat?: string }>
  | Readonly<{ kind: 'sharedString'; index: number }>
  | Readonly<{ kind: 'inlineString'; value: CellText }>
  | Readonly<{ kind: 'boolean'; value: boolean }>
  | Readonly<{ kind: 'error'; code: XlsxCellErrorCode; fallbackCode?:string; errorType?:number;
      propagated?:boolean; propagatedPresent?:boolean; subType?:number; spill?:{rows:number;columns:number} }>
  | Readonly<{ kind: 'formulaString'; value: string }>
  | Readonly<{ kind: 'date'; iso: string }>;

export interface XlsxRichStringModel {
  readonly kind: 'plain' | 'rich';
  readonly text: string;
  readonly preserveSpace: boolean;
  readonly direction: XlsxTextDirection;
  readonly script: XlsxTextScript;
  readonly runs: readonly XlsxRichTextRunModel[];
  readonly phoneticRuns: readonly XlsxPhoneticRunModel[];
  readonly phoneticProperties?: XlsxPhoneticProperties;
}

export type XlsxTextDirection = 'ltr' | 'rtl' | 'mixed' | 'neutral';

export type XlsxTextScript = 'latin' | 'eastAsian' | 'complex' | 'mixed' | 'neutral';

export interface XlsxRichTextRunModel {
  readonly id: string;
  readonly index: number;
  readonly text: string;
  readonly preserveSpace: boolean;
  readonly direction: XlsxTextDirection;
  readonly script: XlsxTextScript;
  readonly properties?: XlsxRichTextRunProperties;
}

export interface XlsxRichTextRunProperties {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly strike?: boolean;
  readonly condense?: boolean;
  readonly extend?: boolean;
  readonly outline?: boolean;
  readonly shadow?: boolean;
  readonly underline?: XlsxRichTextUnderline;
  readonly verticalAlignment?: XlsxRichTextVerticalAlignment;
  readonly fontSize?: number;
  readonly color?: XlsxRichTextColor;
  readonly font?: string;
  readonly family?: number;
  readonly charset?: number;
  readonly scheme?: 'major' | 'minor' | 'none';
}

export type XlsxRichTextUnderline = 'single' | 'double' | 'singleAccounting' | 'doubleAccounting' | 'none';

export type XlsxRichTextVerticalAlignment = 'baseline' | 'superscript' | 'subscript';

export type XlsxRichTextColor =
  | Readonly<{ kind: 'auto' }>
  | Readonly<{ kind: 'rgb'; argb: string }>
  | Readonly<{ kind: 'indexed'; index: number }>
  | Readonly<{ kind: 'theme'; index: number; tint?: number }>;

export interface XlsxPhoneticRunModel {
  readonly id: string;
  readonly index: number;
  readonly start: number;
  readonly end: number;
  readonly text: string;
  readonly preserveSpace: boolean;
}

export interface XlsxPhoneticProperties {
  readonly fontId: number;
  readonly type: XlsxPhoneticType;
  readonly alignment: XlsxPhoneticAlignment;
}

export type XlsxPhoneticType = 'noConversion' | 'fullwidthKatakana' | 'halfwidthKatakana' | 'Hiragana';

export type XlsxPhoneticAlignment = 'noControl' | 'left' | 'center' | 'distributed';

export type XlsxCellErrorCode = typeof XLSX_CELL_ERROR_CODES[number];

export type XlsxCellFormulaModel =
  | XlsxNormalFormulaModel
  | XlsxSharedFormulaMasterModel
  | XlsxSharedFormulaFollowerModel
  | XlsxArrayFormulaModel
  | XlsxDynamicArrayFormulaModel
  | XlsxDataTableFormulaModel;

export interface XlsxNormalFormulaModel extends XlsxFormulaEditCommon, Pick<XlsxFormulaCommonModel,'text'|'inactiveAttributes'> {
  readonly kind: 'normal';
}

export interface XlsxFormulaCommonModel {
  readonly kind: XlsxFormulaKind;
  readonly text: string;
  readonly preserveSpace: boolean;
  readonly calculateCell: boolean;
  readonly assignsValueToName: boolean;
  readonly inactiveAttributes?: XlsxInactiveFormulaAttributes;
}

export type XlsxFormulaKind = 'normal' | 'shared' | 'array' | 'dataTable' | 'dynamicArray';

export interface XlsxInactiveFormulaAttributes {
  readonly range?: XlsxCellRangeReference;
  readonly sharedIndex?: number;
  readonly alwaysCalculateArray?: boolean;
  readonly twoDimensional?: boolean;
  readonly rowInput?: boolean;
  readonly inputCell1?: string;
  readonly inputCell2?: string;
  readonly input1Deleted?: boolean;
  readonly input2Deleted?: boolean;
}

export interface XlsxSharedFormulaMasterModel extends XlsxFormulaCommonModel {
  readonly kind: 'shared';
  readonly role: 'master';
  readonly sharedIndex: number;
  readonly range: XlsxCellRangeReference;
}

export interface XlsxSharedFormulaFollowerModel extends XlsxFormulaCommonModel {
  readonly kind: 'shared';
  readonly role: 'follower';
  readonly sharedIndex: number;
  readonly masterCell?: string;
  readonly range?: XlsxCellRangeReference;
  readonly masterText?: string;
}

export interface XlsxArrayFormulaModel extends XlsxFormulaCommonModel {
  readonly kind: 'array';
  readonly range: XlsxCellRangeReference;
  readonly alwaysCalculateArray: boolean;
}

export interface XlsxDynamicArrayFormulaModel extends XlsxFormulaCommonModel {
  readonly kind: 'dynamicArray';
  readonly range: XlsxCellRangeReference;
  readonly alwaysCalculateArray: boolean;
  readonly dynamicMetadata?: XlsxDynamicArrayMetadataModel;
}

export interface XlsxDynamicArrayMetadataModel {
  readonly partPath: string;
  readonly cellMetadataIndex: number;
  readonly metadataTypeIndex: number;
  readonly futureMetadataIndex: number;
  readonly collapsed: boolean;
  sourceUri?: string;
}

export interface XlsxDataTableFormulaModel extends XlsxFormulaCommonModel {
  readonly kind: 'dataTable';
  readonly range: XlsxCellRangeReference;
  readonly twoDimensional: boolean;
  readonly rowInput: boolean;
  readonly inputCell1?: string;
  readonly inputCell2?: string;
  readonly input1Deleted: boolean;
  readonly input2Deleted: boolean;
}

export interface XlsxFormulaMembershipModel {
  readonly kind: 'array' | 'dataTable' | 'dynamicArray';
  readonly masterCell: string;
  readonly range: string;
}

export interface XlsxMergedCellRangeModel {
  readonly id: string;
  readonly reference: string;
  readonly startCell: string;
  readonly endCell: string;
  readonly topLeftCell: string;
  readonly rowCount: number;
  readonly columnCount: number;
}

export interface XlsxWorksheetExtensionModel {
  readonly id: string;
  readonly index: number;
  readonly kind: XlsxWorksheetExtensionKind;
  readonly uri?: string;
  readonly generation?: number;
  readonly payload: XlsxWorksheetExtensionPayloadModel;
  readonly policy: XlsxWorksheetExtensionPolicy;
}

export type XlsxWorksheetExtensionKind =
  | 'conditionalFormattings'
  | 'dataValidations'
  | 'sparklineGroups'
  | 'slicerList'
  | 'protectedRanges'
  | 'ignoredErrors'
  | 'webExtensions'
  | 'timelineRefs'
  | 'unknown';

export interface XlsxWorksheetExtensionPayloadModel {
  readonly namespaceUri?: string;
  readonly localName: string;
}

export type XlsxWorksheetExtensionPolicy =
  | 'semantic-edit'
  | 'blocked-never-execute'
  | 'preserve-inert';

export interface XlsxWorksheetHyperlinkModel {
  readonly id: string;
  readonly reference: string;
  readonly startCell: string;
  readonly endCell: string;
  readonly kind: XlsxHyperlinkKind;
  readonly relationshipId?: string;
  readonly target?: string;
  readonly location?: string;
  readonly tooltip?: string;
  readonly display?: string;
  readonly activation: XlsxHyperlinkActivation;
  readonly scheme?: string;
}

export type XlsxHyperlinkKind = 'internal' | 'external' | 'none';

export type XlsxHyperlinkActivation = 'allowed' | 'confirmation-required' | 'blocked';

export interface XlsxCommentAuthorModel {
  readonly id: string;
  readonly index: number;
  readonly name: string;
}

export interface XlsxWorksheetCommentModel {
  readonly id: string;
  readonly reference: string;
  readonly authorId: number;
  readonly author: XlsxCommentAuthorModel;
  readonly text: XlsxRichStringModel;
  readonly guid?: string;
  readonly shapeId?: number;
  readonly presentation: XlsxCommentPresentationModel;
}

export type XlsxCommentPresentationModel =
  | Readonly<{
      readonly kind: 'vml-note';
      readonly shapeId?: string;
      readonly visible: boolean;
      readonly moveWithCells: boolean;
      readonly sizeWithCells: boolean;
      readonly anchor: XlsxCommentAnchorModel;
    }>
  | Readonly<{ readonly kind: 'missing' }>;

export interface XlsxCommentAnchorModel {
  readonly from: XlsxCommentAnchorPointModel;
  readonly to: XlsxCommentAnchorPointModel;
}

export interface XlsxCommentAnchorPointModel {
  readonly column: number;
  readonly columnOffset: number;
  readonly row: number;
  readonly rowOffset: number;
}

export interface XlsxDataValidationCollectionModel {
  readonly source: XlsxDataValidationSource;
  readonly disablePrompts: boolean;
  readonly xWindow?: number;
  readonly yWindow?: number;
  explicitXWindow?: boolean;
  explicitYWindow?: boolean;
}

export type XlsxDataValidationSource = 'base' | 'x14';

export interface XlsxDataValidationModel {
  readonly id: string;
  readonly source: XlsxDataValidationSource;
  readonly index: number;
  readonly ranges: readonly string[];
  readonly type: XlsxDataValidationType;
  readonly errorStyle: XlsxDataValidationErrorStyle;
  readonly imeMode: XlsxDataValidationImeMode;
  readonly operator: XlsxDataValidationOperator;
  readonly allowBlank: boolean;
  readonly showDropDown: boolean;
  readonly showInputMessage: boolean;
  readonly showErrorMessage: boolean;
  readonly errorTitle?: string;
  readonly error?: string;
  readonly promptTitle?: string;
  readonly prompt?: string;
  readonly formula1?: string;
  readonly formula2?: string;
  readonly listText?: string;
  readonly uid?: string;
  readonly referenceState?: XlsxDataValidationReferenceState;
}

export type XlsxDataValidationType = 'none' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom';

export type XlsxDataValidationErrorStyle = 'stop' | 'warning' | 'information';

export type XlsxDataValidationImeMode = 'noControl' | 'off' | 'on' | 'disabled' | 'hiragana'
  | 'fullKatakana' | 'halfKatakana' | 'fullAlpha' | 'halfAlpha' | 'fullHangul' | 'halfHangul';

export type XlsxDataValidationOperator = 'between' | 'notBetween' | 'equal' | 'notEqual'
  | 'lessThan' | 'lessThanOrEqual' | 'greaterThan' | 'greaterThanOrEqual';

export interface XlsxDataValidationReferenceState {
  readonly edited: boolean;
  readonly split: boolean;
  readonly adjusted: boolean;
  readonly adjust: boolean;
}

export interface XlsxConditionalFormattingModel {
  readonly id: string;
  readonly index: number;
  readonly ranges: readonly string[];
  readonly pivot: boolean;
  readonly ruleIds: readonly string[];
}

export interface XlsxConditionalFormattingRuleModel {
  readonly id: string;
  readonly formattingId: string;
  readonly formattingIndex: number;
  readonly index: number;
  readonly ranges: readonly string[];
  readonly pivot: boolean;
  readonly type?: XlsxConditionalFormattingType;
  readonly priority: number;
  readonly dxfId?: number;
  readonly stopIfTrue: boolean;
  readonly aboveAverage: boolean;
  readonly percent: boolean;
  readonly bottom: boolean;
  readonly operator?: XlsxConditionalFormattingOperator;
  readonly text?: string;
  readonly timePeriod?: XlsxConditionalFormattingTimePeriod;
  readonly rank?: number;
  readonly stdDev?: number;
  readonly equalAverage: boolean;
  readonly formulas: readonly string[];
  readonly visualRuleKind?: XlsxConditionalFormattingVisualRuleKind;
  visual?: import('./linkedDataBars.js').Visual;
  differentialStyle?: ReturnType<typeof import('./styles.js').resolveXlsxDifferentialFormat>;
  linkedDataBarId?: string;
  uid?: string;
}

export type XlsxConditionalFormattingType = 'expression' | 'cellIs' | 'colorScale' | 'dataBar'
  | 'iconSet' | 'top10' | 'uniqueValues' | 'duplicateValues' | 'containsText'
  | 'notContainsText' | 'beginsWith' | 'endsWith' | 'containsBlanks' | 'notContainsBlanks'
  | 'containsErrors' | 'notContainsErrors' | 'timePeriod' | 'aboveAverage';

export type XlsxConditionalFormattingOperator = 'lessThan' | 'lessThanOrEqual' | 'equal'
  | 'notEqual' | 'greaterThanOrEqual' | 'greaterThan' | 'between' | 'notBetween'
  | 'containsText' | 'notContains' | 'beginsWith' | 'endsWith';

export type XlsxConditionalFormattingTimePeriod = 'today' | 'yesterday' | 'tomorrow'
  | 'last7Days' | 'thisMonth' | 'lastMonth' | 'nextMonth' | 'thisWeek'
  | 'lastWeek' | 'nextWeek';

export type XlsxConditionalFormattingVisualRuleKind = 'colorScale' | 'dataBar' | 'iconSet';

export interface XlsxSparklineGroupModel {
  readonly id: string;
  readonly index: number;
  readonly uid?: string;
  readonly type: XlsxSparklineType;
  readonly manualMax?: number;
  readonly manualMin?: number;
  readonly lineWeight: number;
  readonly dateAxis: boolean;
  readonly dateAxisFormula?: string;
  readonly displayEmptyCellsAs: XlsxSparklineEmptyCells;
  readonly markers: boolean;
  readonly high: boolean;
  readonly low: boolean;
  readonly first: boolean;
  readonly last: boolean;
  readonly negative: boolean;
  readonly displayXAxis: boolean;
  readonly displayHidden: boolean;
  readonly minAxisType: XlsxSparklineAxisType;
  readonly maxAxisType: XlsxSparklineAxisType;
  readonly rightToLeft: boolean;
  readonly colors: Readonly<Partial<Record<XlsxSparklineColorRole, XlsxSparklineColor>>>;
  readonly sparklineIds: readonly string[];
}

export type XlsxSparklineType = 'line' | 'column' | 'stacked';

export type XlsxSparklineEmptyCells = 'span' | 'gap' | 'zero';

export type XlsxSparklineAxisType = 'individual' | 'group' | 'custom';

export type XlsxSparklineColorRole = 'series' | 'negative' | 'axis' | 'markers'
  | 'first' | 'last' | 'high' | 'low';

export interface XlsxSparklineColor {
  readonly rgb?: string;
  readonly theme?: number;
  readonly indexed?: number;
  readonly tint?: number;
}

export interface XlsxSparklineModel {
  readonly id: string;
  readonly groupId: string;
  readonly groupIndex: number;
  readonly index: number;
  readonly dataFormula?: string;
  readonly targetCell: string;
  readonly referenceState: XlsxSparklineReferenceState;
}

export interface XlsxSparklineReferenceState {
  readonly edited: boolean;
  readonly split: boolean;
  readonly adjusted: boolean;
  readonly adjust: boolean;
}

export interface XlsxWorksheetChildModel {
  readonly id: string;
  readonly kind: XlsxWorksheetChildKind;
  readonly position: number;
  readonly occurrence: number;
  readonly attributes: Readonly<Record<string, string>>;
  readonly childElementCount: number;
}

export type XlsxWorksheetChildKind = typeof XLSX_WORKSHEET_CHILD_ORDER[number];

export interface ParsedXlsxCellContent {
  readonly storageType: XlsxCellStorageType;
  readonly content?: XlsxCellContentModel;
  readonly formula?: XlsxCellFormulaModel;
}

export type XlsxTypedCellContentEdit =
  | Readonly<{ kind: 'blank' }>
  | Readonly<{ kind: 'number'; value: number }>
  | Readonly<{ kind: 'sharedString'; index: number }>
  | Readonly<{ kind: 'inlineString'; value: XlsxRichStringEdit }>
  | Readonly<{ kind: 'boolean'; value: boolean }>
  | Readonly<{ kind: 'error'; code: XlsxCellErrorCode; fallbackCode?:string; errorType?:number;
      propagated?:boolean; propagatedPresent?:boolean; subType?:number; spill?:{rows:number;columns:number} }>
  | Readonly<{ kind: 'formulaString'; value: string }>
  | Readonly<{ kind: 'date'; iso: string }>
  | Readonly<{ kind: 'serialDateTime'; value: XlsxLocalDateTime }>
  | Readonly<{ kind: 'time'; value: XlsxTimeOfDayInput }>
  | Readonly<{ kind: 'duration'; value: XlsxDurationInput }>;

export type XlsxRichStringEdit =
  | Readonly<{ readonly kind: 'plain'; readonly text: string; readonly preserveSpace?: boolean } & XlsxRichStringEditCommon>
  | Readonly<{ readonly kind: 'rich'; readonly runs: readonly XlsxRichTextRunEdit[] } & XlsxRichStringEditCommon>;

export interface XlsxRichStringEditCommon {
  readonly phoneticRuns?: readonly XlsxPhoneticRunEdit[];
  readonly phoneticProperties?: Readonly<{
    readonly fontId: number;
    readonly type?: XlsxPhoneticType;
    readonly alignment?: XlsxPhoneticAlignment;
  }>;
}

export interface XlsxPhoneticRunEdit {
  readonly start: number;
  readonly end: number;
  readonly text: string;
  readonly preserveSpace?: boolean;
}

export interface XlsxRichTextRunEdit {
  readonly text: string;
  readonly preserveSpace?: boolean;
  readonly properties?: XlsxRichTextRunProperties;
}

export type XlsxFormulaEdit =
  | Readonly<{ readonly kind: 'normal'; readonly text: string } & XlsxFormulaEditCommon>
  | Readonly<{
      readonly kind: 'shared';
      readonly text: string;
      readonly sharedIndex: number;
      readonly range: string;
    } & XlsxFormulaEditCommon>
  | Readonly<{
      readonly kind: 'array';
      readonly text: string;
      readonly range: string;
      readonly alwaysCalculateArray?: boolean;
    } & XlsxFormulaEditCommon>
  | Readonly<{
      readonly kind: 'dynamicArray';
      readonly text: string;
      readonly range: string;
      readonly alwaysCalculateArray?: boolean;
    } & XlsxFormulaEditCommon>
  | Readonly<{
      readonly kind: 'dataTable';
      readonly text?: string;
      readonly range: string;
      readonly twoDimensional?: boolean;
      readonly rowInput?: boolean;
      readonly inputCell1?: string;
      readonly inputCell2?: string;
      readonly input1Deleted?: boolean;
      readonly input2Deleted?: boolean;
    } & XlsxFormulaEditCommon>;

export interface XlsxFormulaEditCommon {
  readonly preserveSpace?: boolean;
  readonly calculateCell?: boolean;
  readonly assignsValueToName?: boolean;
}

export interface XlsxCopyCellEdit {
  readonly sourceSheetId: string;
  readonly sourceCell: string;
  readonly destinationSheetId: string;
  readonly destinationCell: string;
  readonly paste: XlsxCellPasteKind;
}

export type XlsxCellPasteKind = 'validation' | Extract<
  XlsxMetadataPasteOperation,
  'all' | 'formulas' | 'values' | 'formats'
>;

export type XlsxMetadataPasteOperation =
  | 'validation'
  | 'all'
  | 'formulas'
  | 'values'
  | 'formats'
  | 'comments'
  | 'dataValidation'
  | 'borders'
  | 'columnWidths'
  | 'numberFormats';

export interface XlsxMoveCellEdit {
  readonly sourceSheetId: string;
  readonly sourceCell: string;
  readonly destinationSheetId: string;
  readonly destinationCell: string;
}

export type XlsxCellTransfer =
  | Readonly<{ readonly kind: 'copy' } & XlsxCopyCellEdit>
  | Readonly<{ readonly kind: 'move' } & XlsxMoveCellEdit>;

export interface XlsxCommentAnchorEdit {
  readonly from: XlsxCommentAnchorPointEdit;
  readonly to: XlsxCommentAnchorPointEdit;
  readonly moveWithCells?: boolean;
  readonly sizeWithCells?: boolean;
  kind?: string;
  width?: number;
  height?: number;
  x?: number;
  y?: number;
}

export interface XlsxCommentAnchorPointEdit {
  readonly column: number;
  readonly columnOffset: number;
  readonly row: number;
  readonly rowOffset: number;
}

export interface XlsxSetDataValidationEdit {
  readonly sheetId: string;
  readonly validationId?: string;
  readonly source: XlsxDataValidationSource;
  readonly ranges: readonly string[];
  readonly type: XlsxDataValidationType;
  readonly errorStyle?: XlsxDataValidationErrorStyle;
  readonly imeMode?: XlsxDataValidationImeMode;
  readonly operator?: XlsxDataValidationOperator;
  readonly allowBlank?: boolean;
  readonly showDropDown?: boolean;
  readonly showInputMessage?: boolean;
  readonly showErrorMessage?: boolean;
  readonly errorTitle?: string | null;
  readonly error?: string | null;
  readonly promptTitle?: string | null;
  readonly prompt?: string | null;
  readonly formula1?: string | null;
  readonly formula2?: string | null;
  readonly listText?: string | null;
  readonly referenceState?: Partial<XlsxDataValidationReferenceState>;
  readonly collection?: XlsxDataValidationCollectionEdit;
}

export interface XlsxDataValidationCollectionEdit {
  readonly disablePrompts?: boolean;
  readonly xWindow?: number | null;
  readonly yWindow?: number | null;
}

export interface XlsxSetSparklineGroupEdit {
  readonly sheetId: string;
  readonly groupId?: string;
  readonly type?: XlsxSparklineType;
  readonly manualMax?: number | null;
  readonly manualMin?: number | null;
  readonly lineWeight?: number;
  readonly dateAxis?: boolean;
  readonly dateAxisFormula?: string | null;
  readonly displayEmptyCellsAs?: XlsxSparklineEmptyCells;
  readonly markers?: boolean;
  readonly high?: boolean;
  readonly low?: boolean;
  readonly first?: boolean;
  readonly last?: boolean;
  readonly negative?: boolean;
  readonly displayXAxis?: boolean;
  readonly displayHidden?: boolean;
  readonly minAxisType?: XlsxSparklineAxisType;
  readonly maxAxisType?: XlsxSparklineAxisType;
  readonly rightToLeft?: boolean;
  readonly colors?: Readonly<Partial<Record<XlsxSparklineColorRole, XlsxSparklineColor>>>;
  readonly sparklines: readonly {
    readonly dataFormula?: string | null;
    readonly targetCell: string;
    readonly referenceState?: Partial<XlsxSparklineReferenceState>;
  }[];
}

export interface XlsxWorkbookSheetModel {
  readonly id: string;
  readonly sheetId: number;
  readonly relationshipId: string;
  readonly name: string;
  readonly position: number;
  readonly state: 'visible' | 'hidden' | 'veryHidden';
  readonly kind: XlsxSheetKind;
  readonly capabilities: XlsxSheetCapabilities;
  readonly partPath: string;
}

export type XlsxSheetKind = 'worksheet' | 'chartSheet' | 'dialogSheet' | 'macroSheet';

export interface XlsxSheetCapabilities {
  readonly content: 'grid-read-write' | 'chart-read-only' | 'preserve-only';
  readonly structuralEditing: true;
  readonly execution: 'not-applicable' | 'blocked';
  readonly limitation?:
    | 'chart-sheet-content-unsupported'
    | 'dialog-sheet-content-unsupported'
    | 'macro-sheet-content-unsafe';
}

export interface WorksheetXmlContext {
  readonly sheet: XlsxWorkbookSheetModel;
  readonly source?: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
  readonly sheetData: OoxmlXmlElement;
}

export interface XlsxSetCommentEdit {
  readonly sheetId: string;
  readonly cell: string;
  readonly author: string;
  readonly text: XlsxRichStringEdit;
  readonly visible?: boolean;
  readonly anchor?: XlsxCommentAnchorEdit;
  reset?: boolean;
  noteId?: string;
}

export interface XlsxDeleteCommentEdit {
  readonly sheetId: string;
  readonly cell: string;
  noteId?: string;
}

export interface CommentEditContext {
  readonly inspection: ReturnType<typeof inspectXlsxPackage>;
  readonly sheet: ReturnType<typeof parseXlsxWorkbookModel>['sheets'][number];
  readonly model: ReturnType<typeof parseXlsxWorksheetModel>;
}

export interface XlsxCommentsParseContext {
  readonly stableSheetId: string;
  readonly worksheetPart: string;
  readonly spreadsheetNamespace: string;
  readonly relationshipAttributeNamespace: string;
  readonly documentRelationshipNamespace: string;
  readonly worksheetRoot: OoxmlXmlElement;
}

export interface XlsxWorksheetCommentsModel {
  readonly authors: readonly XlsxCommentAuthorModel[];
  readonly comments: readonly XlsxWorksheetCommentModel[];
  readonly commentsPartPath?: string;
  readonly legacyDrawingPartPath?: string;
}

export interface XlsxWorksheetConditionalFormattingModel {
  readonly formattings: readonly XlsxConditionalFormattingModel[];
  readonly rules: readonly XlsxConditionalFormattingRuleModel[];
  reservedPriorities?: readonly number[];
}

export interface XlsxSetConditionalFormattingRuleEdit {
  readonly sheetId: string;
  readonly ruleId?: string;
  readonly ranges: readonly string[];
  readonly pivot?: boolean;
  readonly type: XlsxConditionalFormattingType;
  readonly priority: number;
  readonly dxfId?: number | null;
  readonly stopIfTrue?: boolean;
  readonly aboveAverage?: boolean;
  readonly percent?: boolean;
  readonly bottom?: boolean;
  readonly operator?: XlsxConditionalFormattingOperator | null;
  readonly text?: string | null;
  readonly timePeriod?: XlsxConditionalFormattingTimePeriod | null;
  readonly rank?: number | null;
  readonly stdDev?: number | null;
  readonly equalAverage?: boolean;
  readonly formulas?: readonly string[];
  kind?: string;
  visual?: import('./linkedDataBars.js').Visual;
}

export interface XlsxDeleteConditionalFormattingRuleEdit {
  readonly sheetId: string;
  readonly ruleId: string;
}

export interface XlsxWorksheetCustomPropertyParseContext {
  readonly stableSheetId: string;
  readonly worksheetPart: string;
  readonly namespaceUri: string;
  readonly relationshipAttributeNamespace: string;
  readonly documentRelationshipNamespace: string;
}

export interface XlsxSetWorksheetCustomPropertiesEdit {
  readonly sheetId: string;
  readonly properties: readonly XlsxWorksheetCustomPropertyEdit[] | null;
  patch?: boolean;
}

export interface XlsxWorksheetCustomPropertyEdit {
  readonly name: string;
  readonly contentType: string;
  readonly dataBase64: string;
}

export type NormalizedCustomPropertyEdit =
  | { readonly name: string; readonly unchanged: true }
  | { readonly name: string; readonly unchanged?: false; readonly contentType: string; readonly bytes: Uint8Array };

export interface PlannedCustomProperty {
  readonly name: string;
  readonly contentType: string;
  readonly bytes?: Uint8Array;
  readonly relationshipId: string;
  readonly partPath: string;
}

export interface XlsxSetCustomSheetViewsEdit {
  readonly sheetId: string;
  readonly views: readonly XlsxCustomSheetViewEdit[] | null;
  append?: boolean;
}

export interface XlsxCustomSheetViewEdit {
  readonly guid: string;
  readonly scale?: number;
  readonly colorId?: number;
  readonly showPageBreaks?: boolean;
  readonly showFormulas?: boolean;
  readonly showGridLines?: boolean;
  readonly showRowColumnHeaders?: boolean;
  readonly showOutlineSymbols?: boolean;
  readonly showZeros?: boolean;
  readonly fitToPage?: boolean;
  readonly printArea?: boolean;
  readonly filter?: boolean;
  readonly showAutoFilter?: boolean;
  readonly hiddenRows?: boolean;
  readonly hiddenColumns?: boolean;
  readonly state?: 'visible' | 'hidden' | 'veryHidden';
  readonly filterUnique?: boolean;
  readonly view?: XlsxWorksheetViewKind;
  readonly showRuler?: boolean;
  readonly topLeftCell?: string;
  readonly pane?: XlsxWorksheetPaneEdit;
  readonly selection?: XlsxWorksheetSelectionEdit;
  readonly rowBreaks?: readonly XlsxPageBreakEdit[];
  readonly columnBreaks?: readonly XlsxPageBreakEdit[];
  readonly pageMargins?: XlsxPageMarginsModel;
  readonly printOptions?: Readonly<Partial<XlsxPrintOptionsModel>>;
  readonly pageSetup?: XlsxPageSetupEdit;
  readonly headerFooter?: XlsxHeaderFooterEdit;
  readonly autoFilter?: XlsxAutoFilterEdit;
  showDataTypeIcons?: boolean;
}

export interface XlsxWorksheetPaneEdit {
  readonly xSplit?: number;
  readonly ySplit?: number;
  readonly topLeftCell?: string;
  readonly activePane?: XlsxWorksheetPanePosition;
  readonly state?: XlsxWorksheetPaneState;
}

export interface XlsxWorksheetSelectionEdit {
  readonly pane?: XlsxWorksheetPanePosition;
  readonly activeCell?: string;
  readonly activeCellId?: number;
  readonly ranges?: readonly string[];
}

export interface XlsxPageBreakEdit {
  readonly id: number;
  readonly min?: number;
  readonly max?: number;
  readonly manual?: boolean;
  readonly pivotCreated?: boolean;
}

export interface XlsxPageSetupEdit {
  readonly paperSize?: number | null;
  readonly paperHeight?: XlsxPositiveUniversalMeasure | null;
  readonly paperWidth?: XlsxPositiveUniversalMeasure | null;
  readonly scale?: number | null;
  readonly firstPageNumber?: number | null;
  readonly fitToWidth?: number | null;
  readonly fitToHeight?: number | null;
  readonly pageOrder?: XlsxPageOrder | null;
  readonly orientation?: XlsxPageOrientation | null;
  readonly usePrinterDefaults?: boolean | null;
  readonly blackAndWhite?: boolean | null;
  readonly draft?: boolean | null;
  readonly cellComments?: XlsxPrintedCellComments | null;
  readonly useFirstPageNumber?: boolean | null;
  readonly errors?: XlsxPrintErrorHandling | null;
  readonly horizontalDpi?: number | null;
  readonly verticalDpi?: number | null;
  readonly copies?: number | null;
  readonly printerSettingsRelationshipId?: string | null;
}

export interface XlsxHeaderFooterEdit {
  readonly differentOddEven?: boolean;
  readonly differentFirst?: boolean;
  readonly scaleWithDocument?: boolean;
  readonly alignWithMargins?: boolean;
  readonly oddHeader?: XlsxHeaderFooterContentEdit | string | null;
  readonly oddFooter?: XlsxHeaderFooterContentEdit | string | null;
  readonly evenHeader?: XlsxHeaderFooterContentEdit | string | null;
  readonly evenFooter?: XlsxHeaderFooterContentEdit | string | null;
  readonly firstHeader?: XlsxHeaderFooterContentEdit | string | null;
  readonly firstFooter?: XlsxHeaderFooterContentEdit | string | null;
}

export interface XlsxHeaderFooterContentEdit {
  readonly sections: readonly {
    readonly position: XlsxHeaderFooterPosition;
    readonly tokens: readonly XlsxHeaderFooterToken[];
  }[];
}

export interface XlsxAutoFilterEdit {
  readonly reference?: string;
  readonly columns?: readonly XlsxFilterColumnEdit[];
  readonly sortState?: XlsxSortStateEdit;
}

export interface XlsxFilterColumnEdit {
  readonly columnId: number;
  readonly hiddenButton?: boolean;
  readonly showButton?: boolean;
  readonly criteria?: XlsxFilterCriteriaEdit;
}

export type XlsxFilterCriteriaEdit = XlsxFilterCriteria;

export interface XlsxSortStateEdit {
  readonly reference: string;
  readonly columnSort?: boolean;
  readonly caseSensitive?: boolean;
  readonly sortMethod?: XlsxSortMethod;
  readonly conditions?: readonly XlsxSortConditionEdit[];
}

export interface XlsxSortConditionEdit {
  readonly reference: string;
  readonly descending?: boolean;
  readonly sortBy?: XlsxSortBy;
  readonly customList?: string;
  readonly differentialFormatId?: number;
  readonly iconSet?: XlsxIconSetType;
  readonly iconId?: number;
}

export interface XlsxWorksheetDataValidationsModel {
  readonly collections: Readonly<{
    readonly base?: XlsxDataValidationCollectionModel;
    readonly x14?: XlsxDataValidationCollectionModel;
  }>;
  readonly validations: readonly XlsxDataValidationModel[];
}

export interface XlsxDeleteDataValidationEdit {
  readonly sheetId: string;
  readonly validationId: string;
}

export interface WorksheetContext {
  readonly sheet: ReturnType<typeof parseXlsxWorkbookModel>['sheets'][number];
  readonly model: ReturnType<typeof parseXlsxWorksheetModel>;
  readonly spreadsheetNamespace: string;
  root?: OoxmlXmlElement;
  namespaceUri?: string;
  partPath?: string;
  document?: OoxmlXmlDocument;
}

export interface OpenWorksheet {
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
}

export type XlsxDefinedNameEdit =
  | Readonly<{ kind: 'renameDefinedName'; name: string; scopeSheetId?: string; newName: string }>
  | Readonly<{ kind: 'moveDefinedNameScope'; name: string; scopeSheetId?: string; destinationScopeSheetId?: string }>
  | Readonly<{
      kind: 'upsertDefinedName';
      comment?: string;
      name: string;
      scopeSheetId?: string;
      formula: string;
      hidden?: boolean;
    }>
  | Readonly<{
      kind: 'deleteDefinedName';
      name: string;
      scopeSheetId?: string;
    }>;

export type XlsxWorksheetEdit =
  | Readonly<{
      readonly kind: 'setCell';
      readonly sheet: string;
      readonly cell: string;
      readonly value: XlsxCellValue;
      readonly formula?: XlsxFormulaEdit;
    }>
  | Readonly<{
      readonly kind: 'setRange';
      readonly sheet: string;
      readonly startCell: string;
      readonly values: readonly (readonly XlsxCellValue[])[];
    }>;

export type XlsxCellValue = string | number | boolean | null;

export interface XlsxCellMutation {
  readonly reference: XlsxCellReference;
  readonly content: XlsxTypedCellContentEdit;
  readonly formula?: XlsxFormulaEdit;
}

export interface XlsxExtensionCatalogModel {
  readonly media?: import('./mediaResources.js').XlsxMedia;
  readonly surveys?: import('./surveyBindings.js').SurveyBindings;
  readonly featureBags?: import('./featurePropertyBags.js').FeatureBags;
  readonly features: readonly XlsxExtensionFeatureModel[];
  readonly unknownSpreadsheetNamespaces: readonly string[];
  readonly activeContent: readonly XlsxActiveContentModel[];
  readonly futureMetadataParts: readonly string[];
}

export interface XlsxExtensionFeatureModel extends XlsxExtensionNamespaceDefinition {}

export interface XlsxExtensionNamespaceDefinition {
  readonly namespaceUri: string;
  readonly generation: number;
  readonly feature: string;
  readonly policy: XlsxExtensionPolicy;
}

export type XlsxExtensionPolicy = 'catalogued-preserve' | 'blocked-never-execute';

export interface XlsxActiveContentModel {
  readonly kind: 'vba' | 'activeX' | 'python' | 'external-code';
  readonly partPath: string;
  readonly relationshipType?: string;
  readonly contentType?: string;
  readonly policy: 'blocked-never-execute';
}

export interface XlsxSetAutoFilterEdit {
  readonly sheetId: string;
  readonly filter: XlsxAutoFilterEdit | null;
}

export interface XlsxSetSortStateEdit {
  readonly sheetId: string;
  readonly sortState: XlsxSortStateEdit | null;
}

export interface XlsxFormulaResolution {
  readonly formula?: XlsxCellFormulaModel;
  readonly membership?: XlsxFormulaMembershipModel;
}

export interface XlsxPackageInspection {
  readonly documentProperties?: OoxmlPackageModel['properties'];
  readonly profile: XlsxNamespaceProfile;
  readonly parts: {
    readonly workbook: string;
    readonly sheets: readonly XlsxSheetPart[];
    readonly sharedStrings?: string;
    readonly styles?: string;
    readonly theme?: string;
    readonly calcChain?: string;
    readonly metadata?: string;
  };
  displayImages?: NonNullable<ReturnType<typeof import('../compatibility/displayImages.js').readDisplayImages>>;
  identity: import('@mokrew/contracts/spreadsheet-package').WorkbookPackageIdentity;
  contentType: string;
}

export interface XlsxSheetPart {
  readonly macroLocale?: string;
  readonly relationshipId: string;
  readonly name: string;
  readonly kind: XlsxSheetKind;
  readonly partPath: string;
}

export interface XlsxDirectFormulaReference {
  readonly sheetName?: string;
  readonly cell: string;
}

export interface XlsxFormulaGridMutation {
  readonly axis: 'row' | 'column';
  readonly mutation: 'insert' | 'delete' | 'move';
  readonly overwrite?:boolean;
  readonly start: number;
  readonly count: number;
  before?: number;
}

export interface XlsxFormulaGridRewriteOptions {
  readonly targetSheetName?: string;
  readonly transformUnqualified?: boolean;
  orthogonal?: {first: number; last: number};
}

export interface DecoratedA1Reference {
  readonly column: number;
  readonly row: number;
  readonly absoluteColumn: boolean;
  readonly absoluteRow: boolean;
}

export interface XlsxGridAxisMutationEdit {
  readonly orthogonal?: { first: number; last: number };
  readonly sheetId: string;
  readonly axis: XlsxGridAxis;
  readonly mutation: XlsxGridAxisMutationKind;
  readonly start: number;
  readonly count: number;
  before?: number;
  overwrite?: boolean;
}

export type XlsxGridAxis = 'row' | 'column';

export type XlsxGridAxisMutationKind = 'insert' | 'delete' | 'move';

export interface XlsxHyperlinkParseContext {
  readonly stableSheetId: string;
  readonly worksheetPart: string;
  readonly spreadsheetNamespace: string;
  readonly relationshipAttributeNamespace: string;
  readonly documentRelationshipNamespace: string;
}

export interface XlsxSetHyperlinkEdit {
  readonly sheetId: string;
  readonly range: string;
  readonly target?: string | null;
  readonly location?: string | null;
  readonly tooltip?: string | null;
  readonly display?: string | null;
}

export interface XlsxDeleteHyperlinkEdit {
  readonly sheetId: string;
  readonly range: string;
}

export interface XlsxMergeCellsEdit {
  readonly sheetId: string;
  readonly range: string;
  readonly discardCoveredContent?: boolean;
}

export interface XlsxUnmergeCellsEdit {
  readonly sheetId: string;
  readonly range: string;
}

export type MetadataRecord = XlsxMetadataBlockModel['records'][number];

export interface XlsxMetadataModel {
  readonly partPath: string;
  readonly types: readonly XlsxMetadataTypeModel[];
  readonly futureMetadata: readonly XlsxFutureMetadataModel[];
  readonly cellMetadata: readonly XlsxMetadataBlockModel[];
  readonly valueMetadata: readonly XlsxMetadataBlockModel[];
  readonly richValues?: XlsxRichValueCatalogModel;
  mdxMetadata?: ReturnType<typeof import('./metadataMdx.js').parseMetadataMdx>['mdxMetadata'];
  indexBase?: number;
}

export interface XlsxFutureMetadataModel {
  readonly name: string;
  readonly blocks: readonly XlsxFutureMetadataBlockModel[];
}

export interface XlsxFutureMetadataBlockModel {
  readonly index: number;
  readonly childElementNames: readonly string[];
  richValueIndex?: number;
}

export interface XlsxRichValueCatalogModel {
  readonly richStyles?: import('./richStyles.js').XlsxRichStyles;
  readonly parts: {
    readonly data: string;
    readonly structure: string;
    readonly types?: string;
    readonly arrays?: string;
    readonly supportingPropertyBags?: string;
    readonly supportingPropertyBagStructures?: string;
    readonly relations?:string;
    readonly webImages?:string;
    readonly richStyles?:string;
  };
  readonly structures: readonly XlsxRichValueStructureModel[];
  readonly values: readonly XlsxRichValueModel[];
  readonly arrays: readonly XlsxRichArrayModel[];
  readonly supportingPropertyBagStructures: readonly XlsxSupportingPropertyBagStructureModel[];
  readonly supportingPropertyBagArrays: readonly XlsxSupportingPropertyBagArrayModel[];
  readonly supportingPropertyBags: readonly XlsxSupportingPropertyBagModel[];
  imageIssues?: readonly string[];
}

export interface XlsxRichValueStructureModel {
  readonly index: number;
  readonly type: string;
  readonly keys: readonly XlsxRichValueKeyModel[];
}

export interface XlsxRichValueKeyModel {
  readonly index: number;
  readonly name: string;
  readonly valueType: XlsxRichValueValueType;
}

export interface XlsxRichArrayModel {
  readonly index: number;
  readonly rows: number;
  readonly columns: number;
  readonly values: readonly XlsxRichArrayValueModel[];
}

export interface XlsxRichArrayValueModel {
  readonly index: number;
  readonly row: number;
  readonly column: number;
  readonly valueType: XlsxRichArrayValueType;
  readonly value: XlsxRichValueScalar;
}

export type XlsxRichArrayValueType = Exclude<XlsxRichValueValueType, 'supportingPropertyBagReference'>;

export interface XlsxSupportingPropertyBagStructureModel {
  readonly index: number;
  readonly keys: readonly XlsxSupportingPropertyBagKeyModel[];
}

export interface XlsxSupportingPropertyBagKeyModel {
  readonly index: number;
  readonly name: string;
  readonly valueType: XlsxSupportingPropertyBagValueType;
}

export type XlsxSupportingPropertyBagValueType =
  | 'number'
  | 'integer'
  | 'boolean'
  | 'string'
  | 'supportingPropertyBagReference'
  | 'supportingPropertyBagArrayReference';

export interface XlsxSupportingPropertyBagArrayModel {
  readonly index: number;
  readonly values: readonly Readonly<{
    readonly index: number;
    readonly valueType: Exclude<XlsxSupportingPropertyBagValueType, 'supportingPropertyBagArrayReference'>;
    readonly value: XlsxSupportingPropertyBagValue;
  }>[];
}

export type XlsxSupportingPropertyBagValue = number | boolean | string
  | Readonly<{ readonly kind: 'supportingPropertyBagReference'; readonly index: number }>
  | Readonly<{ readonly kind: 'supportingPropertyBagArrayReference'; readonly index: number }>;

export interface XlsxSupportingPropertyBagModel {
  readonly index: number;
  readonly structureIndex: number;
  readonly entries: readonly Readonly<{
    readonly index: number;
    readonly key: string;
    readonly valueType: XlsxSupportingPropertyBagValueType;
    readonly value: XlsxSupportingPropertyBagValue;
  }>[];
}

export type RichFlagMap = Readonly<{
  recognizedTypes: ReadonlySet<string>;
  global: ReadonlyMap<string, ReadonlyMap<string, boolean>>;
  byType: ReadonlyMap<string, ReadonlyMap<string, ReadonlyMap<string, boolean>>>;
}>;

export interface XlsxFormulaMetadataAssignmentEdit {
  readonly sheetId: string;
  readonly cell: string;
  readonly content: XlsxTypedCellContentEdit;
  readonly formula: XlsxFormulaEdit;
}

export type FormulaValueCategory = 'blank' | 'number' | 'boolean' | 'string' | 'error';

export type XlsxMetadataCellOperation = 'edit' | 'clearContents';

export interface XlsxWorksheetRichValueEdit {
  readonly sheetId: string;
  readonly cell: string;
  readonly richValue: XlsxRichValueEdit | null;
}

export interface XlsxRichValueEdit {
  readonly type: string;
  readonly fallback?: XlsxRichValueFallbackEdit;
  readonly entries: readonly XlsxRichValueEntryEdit[];
  readonly resources?: XlsxRichValueResourcesEdit;
}

export type XlsxRichValueFallbackEdit =
  | Readonly<{ readonly type: 'number'; readonly value: number }>
  | Readonly<{ readonly type: 'boolean'; readonly value: boolean }>
  | Readonly<{ readonly type: 'error' | 'string'; readonly value: string }>;

export interface XlsxRichValueEntryEdit {
  readonly key: string;
  readonly valueType: XlsxRichValueValueType;
  readonly value: XlsxRichEditValue;
}

export type XlsxRichEditValue = number | boolean | string | XlsxRichResourceReferenceEdit;

export type XlsxRichResourceReferenceEdit =
  | Readonly<{ readonly kind: 'local'; readonly id: string }>
  | Readonly<{ readonly kind: 'existing'; readonly index: number }>;

export interface XlsxRichValueResourcesEdit {
  readonly richValues?: readonly XlsxRichValueResourceEdit[];
  readonly arrays?: readonly XlsxRichArrayResourceEdit[];
  readonly supportingPropertyBags?: readonly XlsxSupportingPropertyBagResourceEdit[];
  readonly supportingPropertyBagArrays?: readonly XlsxSupportingPropertyBagArrayResourceEdit[];
}

export interface XlsxRichValueResourceEdit {
  readonly id: string;
  readonly type: string;
  readonly fallback?: XlsxRichValueFallbackEdit;
  readonly entries: readonly XlsxRichValueEntryEdit[];
}

export interface XlsxRichArrayResourceEdit {
  readonly id: string;
  readonly rows: number;
  readonly columns: number;
  readonly values: readonly XlsxRichArrayValueEdit[];
}

export interface XlsxRichArrayValueEdit {
  readonly valueType: XlsxRichArrayValueType;
  readonly value: XlsxRichEditValue;
}

export interface XlsxSupportingPropertyBagResourceEdit {
  readonly id: string;
  readonly entries: readonly XlsxSupportingPropertyBagEntryEdit[];
}

export interface XlsxSupportingPropertyBagEntryEdit {
  readonly key: string;
  readonly valueType: XlsxSupportingPropertyBagValueType;
  readonly value: XlsxRichEditValue;
}

export interface XlsxSupportingPropertyBagArrayResourceEdit {
  readonly id: string;
  readonly values: readonly XlsxSupportingPropertyBagArrayValueEdit[];
}

export interface XlsxSupportingPropertyBagArrayValueEdit {
  readonly valueType: Exclude<XlsxSupportingPropertyBagValueType, 'supportingPropertyBagArrayReference'>;
  readonly value: XlsxRichEditValue;
}

export interface SupportingPropertyBagParts {
  readonly data: string;
  readonly structures: string;
}

export interface WorksheetCellTarget {
  readonly partPath: string;
  readonly source?: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
  readonly sheetData: OoxmlXmlElement;
  readonly cell: OoxmlXmlElement;
}

export interface XlsxSharedStringTableModel {
  readonly partPath: string;
  readonly declaredCount?: number;
  readonly declaredUniqueCount?: number;
  readonly referenceCount: number;
  readonly uniqueCount: number;
  readonly items: readonly XlsxSharedStringItemModel[];
}

export interface XlsxSharedStringItemModel extends XlsxRichStringModel {
  readonly id: string;
  readonly index: number;
  readonly referenceCount: number;
}

export interface XlsxSharedStringCellEdit {
  readonly sheetId: string;
  readonly cell: string;
  readonly item: XlsxRichStringEdit;
  scope?: string;
}

export interface SharedStringPartModel {
  readonly declaredCount?: number;
  readonly declaredUniqueCount?: number;
  readonly items: readonly XlsxRichStringModel[];
}

export interface RawSharedStringPart {
  readonly source?: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
  readonly directItems: readonly OoxmlXmlElement[];
}

export interface XlsxSmartTagPropertiesModel {
  readonly embed: boolean;
  readonly show: XlsxSmartTagShow;
}

export type XlsxSmartTagShow = 'all' | 'none' | 'noIndicator';

export interface XlsxSmartTagTypeModel {
  readonly id: string;
  readonly index: number;
  readonly namespaceUri?: string;
  readonly name?: string;
  readonly url?: string;
  readonly activation: 'inert-never-invoke-provider';
}

export interface XlsxSetSmartTagRegistryEdit {
  readonly registry: XlsxSmartTagRegistryEdit | null;
}

export interface XlsxSmartTagRegistryEdit {
  readonly properties?: Readonly<Partial<XlsxSmartTagPropertiesModel>>;
  readonly types: readonly XlsxSmartTagTypeEdit[];
}

export interface XlsxSmartTagTypeEdit {
  readonly namespaceUri?: string;
  readonly name?: string;
  readonly url?: string;
}

export interface XlsxSetWorksheetSmartTagsEdit {
  readonly sheetId: string;
  readonly cells: readonly XlsxCellSmartTagsEdit[] | null;
}

export interface XlsxCellSmartTagsEdit {
  readonly reference: string;
  readonly tags: readonly XlsxCellSmartTagEdit[];
}

export interface XlsxCellSmartTagEdit {
  readonly typeIndex: number;
  readonly deleted?: boolean;
  readonly xmlBased?: boolean;
  readonly properties?: readonly XlsxCellSmartTagPropertyEdit[];
}

export interface XlsxCellSmartTagPropertyEdit {
  readonly key: string;
  readonly value: string;
}

export interface XlsxWorksheetSparklinesModel {
  readonly groups: readonly XlsxSparklineGroupModel[];
  readonly sparklines: readonly XlsxSparklineModel[];
}

export interface XlsxDeleteSparklineGroupEdit {
  readonly sheetId: string;
  readonly groupId: string;
}

export interface XlsxSetWebPublishItemsEdit {
  readonly sheetId: string;
  readonly items: readonly XlsxWebPublishItemEdit[] | null;
  patch?: boolean;
}

export interface XlsxWebPublishItemEdit {
  readonly id: number;
  readonly divId: string;
  readonly sourceType: XlsxWebSourceType;
  readonly sourceReference?: string;
  readonly sourceObject?: string;
  readonly destinationFile: string;
  readonly title?: string;
  readonly autoRepublish?: boolean;
}

export type XlsxWorkbookStructureEdit =
  | Readonly<{ kind: 'addSheet'; name: string; position?: number }>
  | Readonly<{ kind: 'renameSheet'; sheetId: string; name: string; workbookName?: string }>
  | Readonly<{ kind: 'copySheet'; sheetId: string; name: string; position?: number }>
  | Readonly<{ kind: 'moveSheet'; sheetId: string; position: number }>
  | Readonly<{ kind: 'setSheetState'; sheetId: string; state: 'visible' | 'hidden' | 'veryHidden' }>
  | Readonly<{ kind: 'deleteSheet'; sheetId: string }>;

export interface WorkbookEditContext {
  readonly inspection: ReturnType<typeof inspectXlsxPackage>;
  readonly model: ReturnType<typeof parseXlsxWorkbookModel>;
  readonly packageModel: OoxmlPackageModel;
  readonly partPath: string;
  readonly document: OoxmlXmlDocument;
  readonly root: OoxmlXmlElement;
  readonly sheetsContainers: readonly OoxmlXmlElement[];
}

export type XlsxWorkbookResourceEdit =
  | Readonly<{ kind: 'setConnection'; name?: string; description?: string; localSpec?: string;
      textEncoding?: { codePage: number } | { characterSet: string } | { fileType: string };
      connectionId: number; background?: boolean; refreshOnLoad?: boolean; saveData?: boolean; keepAlive?: boolean }>
  | Readonly<{ kind: 'removeConnection'; connectionId: number }>
  | Readonly<{ kind: 'setPivotCache'; cacheId: number; saveData?: boolean; refreshOnLoad?: boolean }>
  | Readonly<{ kind: 'removePivotCache'; cacheId: number }>
  | Readonly<{ kind: 'removeExternalReference'; externalReferenceId: string; keepValues?: boolean; part?: string }>
  | Readonly<{
      kind: 'setWebPublishing';
      objectChanges?: readonly {
        id: number; divId?: string | null; destinationFile?: string | null; sourceObject?: string | null;
        title?: string | null; autoRepublish?: boolean | null;
      }[];
      css?: boolean;
      thicket?: boolean;
      longFileNames?: boolean;
      vml?: boolean;
      allowPng?: boolean;
      targetScreenSize?: string | null;
      dpi?: number | null;
      codePage?: number | null;
      characterSet?: string | null;
    }>
  | Readonly<{
      kind: 'upsertCustomView';
      guid: string;
      name: string;
      activeSheet: number;
      includePrintSettings?: boolean;
    }>
  | Readonly<{ kind: 'deleteCustomView'; guid: string }>;

export interface XlsxWorkbookResourceCatalog {
  readonly localCubes: Readonly<ReturnType<typeof import('./localCubeModel.js').parseXlsxLocalCubeDefinitions>>;
  readonly webPublishObjects: ReturnType<typeof import('./webPublish.js').parseXlsxWebPublishItems>;
  readonly volatileDependencies?: ReturnType<typeof import('./volatileDependencies.js').parseVolatileDependencies>;
  readonly externalReferences: readonly XlsxExternalReferenceModel[];
  readonly connections: readonly XlsxConnectionModel[];
  readonly pivotCaches: readonly XlsxPivotCacheModel[];
  readonly webPublishing?: XlsxWebPublishingModel;
  readonly customWorkbookViews: readonly XlsxCustomWorkbookViewModel[];
}

export interface XlsxExternalReferenceModel {
  readonly id: string;
  readonly relationshipId: string;
  readonly partPath: string;
  readonly externalTarget?: string;
  readonly sheetNames: readonly string[];
  readonly policy: 'inert-no-auto-refresh';
  kind?: string;
}

export interface XlsxConnectionModel {
  readonly localSpec?: string;
  readonly description?: string;
  readonly deleted: boolean;
  readonly id: string;
  readonly connectionId: number;
  readonly name: string;
  readonly type?: number;
  readonly refreshedVersion?: number;
  readonly background: boolean;
  readonly refreshOnLoad: boolean;
  readonly saveData: boolean;
  readonly keepAlive: boolean;
  readonly source?: Readonly<{
    kind: 'database';
    connectionString?: string;
    command?: string;
    commandType?: number;
  }>;
  readonly policy: 'inert-no-auto-refresh';
}

export interface XlsxPivotCacheModel {
  readonly id: string;
  readonly cacheId: number;
  readonly relationshipId: string;
  readonly partPath: string;
  readonly saveData: boolean;
  readonly refreshOnLoad: boolean;
  readonly recordCount?: number;
  readonly source?: Readonly<{
    kind: 'worksheet';
    sheetName?: string;
    reference?: string;
    definedName?: string;
  }>;
  readonly policy: 'preserve-cache-no-auto-refresh';
}

export interface XlsxWebPublishingModel {
  readonly css: boolean;
  readonly thicket: boolean;
  readonly longFileNames: boolean;
  readonly vml: boolean;
  readonly allowPng: boolean;
  readonly targetScreenSize?: string;
  readonly dpi?: number;
  readonly codePage?: number;
  readonly characterSet?: string;
}

export interface XlsxCustomWorkbookViewModel {
  readonly id: string;
  readonly name: string;
  readonly guid: string;
  readonly activeSheet: number;
  readonly includePrintSettings?: boolean;
}

export interface XlsxWorksheetFormatPropertiesEdit {
  readonly sheetId: string;
  readonly baseColumnWidth?: number | null;
  readonly defaultColumnWidth?: number | null;
  readonly defaultRowHeight?: number;
  readonly customHeight?: boolean | null;
  readonly zeroHeight?: boolean | null;
  readonly thickTop?: boolean | null;
  readonly thickBottom?: boolean | null;
  readonly dyDescent?: number | null;
}

export interface XlsxWorksheetColumnPropertiesEdit {
  readonly sheetId: string;
  readonly min: number;
  readonly max: number;
  readonly width?: number | null;
  readonly styleIndex?: number | null;
  readonly hidden?: boolean | null;
  readonly bestFit?: boolean | null;
  readonly customWidth?: boolean | null;
  readonly phonetic?: boolean | null;
  readonly outlineLevel?: number | null;
  readonly collapsed?: boolean | null;
  outlineManualHidden?: boolean;
}

export interface XlsxWorksheetRowPropertiesEdit {
  readonly outlineManualHidden?: boolean;
  readonly sheetId: string;
  readonly row: number;
  readonly styleIndex?: number | null;
  readonly customFormat?: boolean | null;
  readonly height?: number | null;
  readonly hidden?: boolean | null;
  readonly customHeight?: boolean | null;
  readonly outlineLevel?: number | null;
  readonly collapsed?: boolean | null;
  readonly thickTop?: boolean | null;
  readonly thickBottom?: boolean | null;
  readonly phonetic?: boolean | null;
  readonly dyDescent?: number | null;
}

export interface KnownWorksheetExtension {
  readonly uri: string;
  readonly kind: Exclude<XlsxWorksheetExtensionKind, 'unknown'>;
  readonly generation: number;
  readonly namespaceUri: string;
  readonly localName: string;
  readonly policy: Exclude<XlsxWorksheetExtensionPolicy, 'preserve-inert'>;
}

export interface XlsxWorksheetCellPropertiesEdit {
  readonly sheetId: string;
  readonly cell: string;
  readonly styleIndex?: number | null;
  readonly cellMetadataIndex?: number | null;
  readonly valueMetadataIndex?: number | null;
  readonly phonetic?: boolean | null;
}

export interface XlsxWorksheetTypedCellEdit {
  readonly sheetId: string;
  readonly cell: string;
  readonly content: XlsxTypedCellContentEdit;
  readonly formula?: XlsxFormulaEdit;
}

export interface ResolvedXlsxRow {
  readonly element: OoxmlXmlElement;
  readonly index: number;
}

export interface ResolvedXlsxCell {
  readonly element: OoxmlXmlElement;
  readonly reference: XlsxCellReference;
  readonly address: string;
}

export interface XlsxWorksheetPhoneticPropertiesEdit {
  readonly sheetId: string;
  readonly properties: Readonly<{
    readonly fontId: number;
    readonly type?: XlsxPhoneticType;
    readonly alignment?: XlsxPhoneticAlignment;
  }> | null;
  patch?: boolean;
}

export type XlsxPageBreakAxis = 'row' | 'column';

export interface XlsxWorksheetPrintSettingsEdit {
  readonly sheetId: string;
  readonly printOptions?: Readonly<Partial<XlsxPrintOptionsModel>> | null;
  readonly pageMargins?: XlsxPageMarginsModel | null;
  readonly pageSetup?: XlsxPageSetupEdit | null;
  readonly headerFooter?: XlsxHeaderFooterEdit | null;
  readonly rowBreaks?: readonly XlsxPageBreakEdit[] | null;
  readonly columnBreaks?: readonly XlsxPageBreakEdit[] | null;
}

export type XlsxHeaderFooterContentField = 'oddHeader' | 'oddFooter' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter';

export interface XlsxSetWorksheetProtectionEdit {
  readonly sheetId: string;
  readonly protection: XlsxWorksheetProtectionEdit | null;
}

export interface XlsxWorksheetProtectionEdit {
  readonly verifier?: XlsxPasswordVerifier | null;
  readonly sheet?: boolean;
  readonly objects?: boolean;
  readonly scenarios?: boolean;
  readonly formatCells?: boolean;
  readonly formatColumns?: boolean;
  readonly formatRows?: boolean;
  readonly insertColumns?: boolean;
  readonly insertRows?: boolean;
  readonly insertHyperlinks?: boolean;
  readonly deleteColumns?: boolean;
  readonly deleteRows?: boolean;
  readonly selectLockedCells?: boolean;
  readonly sort?: boolean;
  readonly autoFilter?: boolean;
  readonly pivotTables?: boolean;
  readonly selectUnlockedCells?: boolean;
}

export interface XlsxSetProtectedRangesEdit {
  readonly sheetId: string;
  readonly ranges: readonly XlsxProtectedRangeEdit[] | null;
}

export interface XlsxProtectedRangeEdit {
  readonly name: string;
  readonly ranges: readonly string[];
  readonly verifier?: XlsxPasswordVerifier;
  readonly securityDescriptors?: readonly string[];
}

export interface XlsxSetScenariosEdit {
  readonly sheetId: string;
  readonly scenarios: XlsxScenarioCollectionEdit | null;
}

export interface XlsxScenarioCollectionEdit {
  readonly current?: number;
  readonly show?: number;
  readonly summaryRanges?: readonly string[];
  readonly items: readonly XlsxScenarioEdit[];
}

export interface XlsxScenarioEdit {
  readonly name: string;
  readonly locked?: boolean;
  readonly hidden?: boolean;
  readonly user?: string;
  readonly comment?: string;
  readonly inputs: readonly XlsxScenarioInputEdit[];
}

export interface XlsxScenarioInputEdit {
  readonly reference: string;
  readonly value: string;
  readonly deleted?: boolean;
  readonly undone?: boolean;
  readonly numberFormatId?: number;
}

export interface XlsxSetCellWatchesEdit {
  readonly sheetId: string;
  readonly watches: readonly XlsxCellWatchEdit[] | null;
}

export interface XlsxCellWatchEdit {
  readonly reference: string;
}

export interface XlsxSetIgnoredErrorsEdit {
  readonly sheetId: string;
  readonly errors: readonly XlsxIgnoredErrorEdit[] | null;
}

export interface XlsxIgnoredErrorEdit extends Partial<Readonly<Record<XlsxIgnoredErrorBooleanField, boolean>>> {
  readonly misleadingFormat?: boolean;
  readonly ranges: readonly string[];
}

export interface WorksheetReviewEditContext {
  readonly source?: string;
  readonly document: ReturnType<typeof parseOoxmlXml>;
  readonly root: OoxmlXmlElement;
  readonly partPath: string;
  readonly namespaceUri: string;
}

export interface XlsxWorksheetPropertiesEdit {
  readonly sheetId: string;
  readonly syncHorizontal?: boolean;
  readonly syncVertical?: boolean;
  readonly syncReference?: string | null;
  readonly transitionEvaluation?: boolean;
  readonly transitionEntry?: boolean;
  readonly published?: boolean;
  readonly codeName?: string | null;
  readonly filterMode?: boolean;
  readonly enableFormatConditionsCalculation?: boolean;
  summaryBelow?: boolean;
  autoPageBreaks?: boolean;
  fitToPage?: boolean;
}

export interface XlsxWorksheetViewStateEdit {
  readonly sheetId: string;
  readonly workbookViewId: number;
  readonly windowProtection?: boolean;
  readonly showFormulas?: boolean;
  readonly showGridLines?: boolean;
  readonly showRowColumnHeaders?: boolean;
  readonly showZeros?: boolean;
  readonly rightToLeft?: boolean;
  readonly tabSelected?: boolean;
  readonly showRuler?: boolean;
  readonly showOutlineSymbols?: boolean;
  readonly defaultGridColor?: boolean;
  readonly showWhiteSpace?: boolean;
  readonly showDataTypeIcons?: boolean;
  readonly view?: XlsxWorksheetViewKind;
  readonly topLeftCell?: string | null;
  readonly colorId?: number | null;
  readonly zoomScale?: number | null;
  readonly zoomScaleNormal?: number | null;
  readonly zoomScaleSheetLayoutView?: number | null;
  readonly zoomScalePageLayoutView?: number | null;
  readonly pane?: XlsxWorksheetPaneEdit | null;
  readonly selections?: readonly XlsxWorksheetSelectionEdit[];
}

export type OfficeSpreadsheetSheet = import('./worksheetProjection.js').ProjectedSheet;
export type OpaqueSpreadsheetSheet = ReturnType<typeof parseXlsxWorkbookModel>['sheets'][number] & {
  maxRow: number; maxColumn: number; rows: OfficeSpreadsheetRow[]; diagnostics: string[];
};

export interface OfficeSpreadsheetPhoneticProperties {
  fontId: number;
  type: 'noConversion' | 'fullwidthKatakana' | 'halfwidthKatakana' | 'Hiragana';
  alignment: 'noControl' | 'left' | 'center' | 'distributed';
}

export interface OfficeSpreadsheetPrintSettings {
  options?: {
    horizontalCentered: boolean;
    verticalCentered: boolean;
    headings: boolean;
    gridLines: boolean;
    gridLinesSet: boolean;
  };
  margins?: {
    left: number;
    right: number;
    top: number;
    bottom: number;
    header: number;
    footer: number;
  };
  pageSetup?: XlsxPageSetupModel;
  headerFooter?: XlsxHeaderFooterModel;
  rowBreaks?: XlsxPageBreakCollectionModel;
  columnBreaks?: XlsxPageBreakCollectionModel;
}

export interface OfficeSpreadsheetRow {
  index: number;
  cells: OfficeSpreadsheetCell[];
}

export interface OfficeSpreadsheetCell {
  ref: string;
  row: number;
  column: number;
  value: string;
  rawValue?: string;
  formula?: string;
  formulaBarValue?: string;
  dataType?: OfficeSpreadsheetDataType;
  styleId?: string;
  colSpan?: number;
  rowSpan?: number;
  hyperlink?: OfficeSpreadsheetHyperlink;
  textKind?: string;
  style?: Partial<ReturnType<typeof import('./cellPresentation.js').previewCellStyle>> |
    ReturnType<typeof import('./cellPresentation.js').previewDifferentialStyle>;
  occupied?: boolean;
}

export interface OfficeSpreadsheetDataType {
  type: string;
  displayText?: string;
  fallbackText?: string;
  icon?: { kind: 'named'; value: string; visible: boolean };
  cardFields: OfficeSpreadsheetDataTypeField[];
  dotNotationKeys: string[];
  autoCompleteKeys: string[];
}

export interface OfficeSpreadsheetDataTypeField {
  key: string;
  valueType: string;
  value: XlsxRichValueScalar;
}

export interface OfficeSpreadsheetHyperlink {
  ref: string;
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
  kind: 'internal' | 'external' | 'none';
  target?: string;
  location?: string;
  tooltip?: string;
  display?: string;
  activation: 'allowed' | 'confirmation-required' | 'blocked';
}

export interface OfficeSpreadsheetMerge {
  ref: string;
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
}

export interface OfficeSpreadsheetComment {
  ref: string;
  author: string;
  text: string;
  richText: boolean;
  visible: boolean;
  anchor?: {
    from: { column: number; columnOffset: number; row: number; rowOffset: number };
    to: { column: number; columnOffset: number; row: number; rowOffset: number };
  };
}

export interface OfficeSpreadsheetDataValidation {
  id: string;
  source: 'base' | 'x14';
  ranges: string[];
  type: 'none' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom';
  errorStyle: 'stop' | 'warning' | 'information';
  imeMode: 'noControl' | 'off' | 'on' | 'disabled' | 'hiragana' | 'fullKatakana' | 'halfKatakana'
    | 'fullAlpha' | 'halfAlpha' | 'fullHangul' | 'halfHangul';
  operator: 'between' | 'notBetween' | 'equal' | 'notEqual' | 'lessThan' | 'lessThanOrEqual'
    | 'greaterThan' | 'greaterThanOrEqual';
  allowBlank: boolean;
  showDropDown: boolean;
  showInputMessage: boolean;
  showErrorMessage: boolean;
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
  formula1?: string;
  formula2?: string;
  listText?: string;
  uid?: string;
  referenceState?: { edited: boolean; split: boolean; adjusted: boolean; adjust: boolean };
}

export interface OfficeSpreadsheetConditionalFormattingRule {
  id: string;
  formattingId: string;
  ranges: string[];
  pivot: boolean;
  type?: 'expression' | 'cellIs' | 'colorScale' | 'dataBar' | 'iconSet' | 'top10'
    | 'uniqueValues' | 'duplicateValues' | 'containsText' | 'notContainsText' | 'beginsWith'
    | 'endsWith' | 'containsBlanks' | 'notContainsBlanks' | 'containsErrors'
    | 'notContainsErrors' | 'timePeriod' | 'aboveAverage';
  priority: number;
  dxfId?: number;
  stopIfTrue: boolean;
  aboveAverage: boolean;
  percent: boolean;
  bottom: boolean;
  operator?: 'lessThan' | 'lessThanOrEqual' | 'equal' | 'notEqual' | 'greaterThanOrEqual'
    | 'greaterThan' | 'between' | 'notBetween' | 'containsText' | 'notContains'
    | 'beginsWith' | 'endsWith';
  text?: string;
  timePeriod?: 'today' | 'yesterday' | 'tomorrow' | 'last7Days' | 'thisMonth' | 'lastMonth'
    | 'nextMonth' | 'thisWeek' | 'lastWeek' | 'nextWeek';
  rank?: number;
  stdDev?: number;
  equalAverage: boolean;
  formulas: string[];
  visualRuleKind?: 'colorScale' | 'dataBar' | 'iconSet';
  visual?: import('./linkedDataBars.js').Visual;
  differentialStyle?: ReturnType<typeof import('./styles.js').resolveXlsxDifferentialFormat>;
}

export interface OfficeSpreadsheetSparklineGroup {
  id: string;
  uid?: string;
  type: 'line' | 'column' | 'stacked';
  manualMax?: number;
  manualMin?: number;
  lineWeight: number;
  dateAxis: boolean;
  dateAxisFormula?: string;
  displayEmptyCellsAs: 'span' | 'gap' | 'zero';
  markers: boolean;
  high: boolean;
  low: boolean;
  first: boolean;
  last: boolean;
  negative: boolean;
  displayXAxis: boolean;
  displayHidden: boolean;
  minAxisType: 'individual' | 'group' | 'custom';
  maxAxisType: 'individual' | 'group' | 'custom';
  rightToLeft: boolean;
  colors: Partial<Record<'series' | 'negative' | 'axis' | 'markers' | 'first' | 'last' | 'high' | 'low', {
    rgb?: string; theme?: number; indexed?: number; tint?: number;
  }>>;
  sparklines: { id: string; dataFormula?: string; targetCell: string }[];
}

export interface OfficeWorkbookPreview extends Pick<ReturnType<typeof parseXlsxWorkbookModel>,
  'identity' | 'documentProperties' | 'views' | 'customWorkbookViews' | 'advancedData' |
  'connections' | 'pivotCaches' | 'externalReferences' | 'extensions'> {
  sheets: (OfficeSpreadsheetSheet | OpaqueSpreadsheetSheet)[];
  formulaFunctions: typeof import('./formulaLanguage.js').XLSX_FORMULA_FUNCTION_CATALOG;
}

// Extension fields are supplied by the active formula provider or workbook editor.
// Internal editing helpers also accept the payload after dispatch has consumed the command kind.
export type SpreadsheetReadView = Pick<SpreadsheetSnapshot,
  'workbook' | 'worksheets' | 'sharedStrings' | 'numberFormatRanges' | 'textResources' | 'metadataCatalog' |
  'conditionalStyles' | 'source'>;

type GridMeta = ReturnType<typeof import('@mokrew/document/metadata/metadata').createNodeMeta>;
type ToolPages = import('../ast/rowPages.js').XlsxRowPages;
export type ToolCell = XlsxWorksheetCellModel | ToolPages['cells'][number] &
  Partial<Omit<XlsxWorksheetCellModel,'formula'|'content'>>;
export type ToolSheet = {
  meta?:GridMeta;
  opaqueSource?:false;
} & (XlsxWorksheetModel & {pages?:never} | Omit<XlsxWorksheetModel,'rows'|'cells'> & {
  pages:ToolPages;
  cells:readonly ToolCell[];
  rows:import('./calculationTypes.js').CalculationSheet['rows'];
});
type UnavailableToolSheet = import('./calculationTypes.js').CalculationSheet & {opaqueSource:true;id:string;name:string};
export interface SpreadsheetDataToolView {
  readonly workbook: import('./calculationTypes.js').CalendarWorkbook;
  readonly sharedStrings: import('./calculationTypes.js').StringTable;
  readonly worksheets: ReadonlyMap<string, ToolSheet|UnavailableToolSheet>;
  readonly numberFormatRanges?: NonNullable<import('../ast/agentView.js').XlsxReadAst['numberFormatRanges']>;
}

type WorkbookModel = ReturnType<typeof parseXlsxWorkbookModel>;
type NodeMeta = ReturnType<typeof import('../ast/workbookAst.js').createXlsxNodeMeta>;
export type BoundWorkbook = Omit<WorkbookModel, 'sheets'> & {
  readonly sheets: ReturnType<typeof import('./specialSheets.js').bindSpecialSheets>;
  readonly meta: NodeMeta;
};
type PageIndex = import('../ast/rowPages.js').XlsxRowPages;
type NormalSheet = import('./worksheetProjection.js').PreviewWorksheet;
export type EmptySheet = import('./worksheetProjection.js').OpaqueSource & {
  readonly views: readonly never[];
  readonly columnRanges: readonly never[];
  readonly mergedRanges: readonly never[];
  readonly cellPresentations: ReadonlyMap<string, never>;
  readonly pages?: never;
};
type PagedSheet = Omit<NormalSheet, 'cells' | 'rows'> & {
  readonly pages: PageIndex;
  readonly rows: readonly (PageIndex['rows'][number] & Partial<XlsxWorksheetRowModel>)[];
  readonly cells: readonly ToolCell[];
};
export type BoundWorksheet = (NormalSheet & { pages?: never } | PagedSheet | EmptySheet & {
  [P in Exclude<keyof XlsxWorksheetModel,keyof EmptySheet>]?: never;
}) & { readonly meta: NodeMeta };
export interface ParseDiagnostic {
  readonly partPath?: string;
  readonly message: string;
  readonly code?: string;
  readonly sourceNodeId?: string;
  readonly relationshipId?: string;
}

type RawPreview = ReturnType<typeof import('@mokrew/document/opc/projection/documentPreview').createOpcDocumentPreview<{workbook:OfficeWorkbookPreview}>>;
export type PreviewCell = Omit<OfficeSpreadsheetCell, 'rawValue' | 'value'> & {
  value: string | number | boolean;
  rawValue?: string | number | boolean;
  cellImage?: {resourceId: string; partPath: string; relationshipId: string; alt: string; displayMode?: string | number};
  temporal?: NonNullable<XlsxCellPresentation['temporal']>;
  richText?: Extract<ReturnType<typeof import('./cellPresentation.js').previewTextDetails>, {richText:object}>['richText'];
};
type PreviewSummary = Pick<OfficeSpreadsheetSheet, 'id' | 'name' | 'partPath' | 'state' | 'position'> & {
  readonly sheetId?: number | null;
  readonly maxRow: number;
  readonly maxColumn: number;
  readonly rows: readonly (Omit<OfficeSpreadsheetRow, 'cells'> & {
    readonly cells: readonly PreviewCell[];
  })[];
};
type PreviewDisplay = Omit<OfficeSpreadsheetSheet, keyof PreviewSummary | 'layout' | 'merges'>;
type PreviewLayout = NonNullable<OfficeSpreadsheetSheet['layout']>;
export type PreviewSheet = PreviewSummary & {
  [K in keyof PreviewDisplay]?: PreviewDisplay[K] extends (infer T)[] ? readonly T[] : PreviewDisplay[K];
} & {
  readonly layout?: Partial<Omit<PreviewLayout, 'rows' | 'columns'>> & {
    rows: readonly PreviewLayout['rows'][number][];
    columns: readonly XlsxWorksheetColumnRangeModel[];
  };
  readonly merges?: readonly (OfficeSpreadsheetMerge | {
    reference: string; topLeftCell: string; startRow: number; startColumn: number; endRow: number; endColumn: number;
  })[];
};
export type BookPreview = Omit<RawPreview, 'warnings' | 'workbook'> & {
  readonly deferred?: boolean;
  readonly warnings: readonly string[];
  readonly workbook: Partial<Omit<OfficeWorkbookPreview, 'formulaFunctions' | 'sheets'>> & {
    readonly sheets: readonly PreviewSheet[];
    readonly formulaFunctions: readonly OfficeWorkbookPreview['formulaFunctions'][number][];
  };
};

type MetadataPlan = import('./metadataEditor.js').MetadataPlan;
type ScalarWrite = Omit<Extract<XlsxWorksheetEdit, {kind: 'setCell'}>, 'kind'> & {
  readonly kind: 'sheet.setCell';
};
export type GridCellWrite = (ScalarWrite | (XlsxWorksheetTypedCellEdit & {kind: 'sheet.setTypedCell'})) & {
  readonly metadataPlan?: MetadataPlan;
  readonly preserveChain?: boolean;
  readonly scalarCacheCurrent?: boolean;
};
export type AxisEdit =
  | { kind: 'sheet.insertRows'; sheetId: string; beforeRow: number; count: number }
  | { kind: 'sheet.insertColumns'; sheetId: string; beforeColumn: number; count: number }
  | { kind: 'workbook.renameSheet'; sheetId: string; name: string };
export type GridEdit =
  | GridCellWrite
  | AxisEdit
  | (XlsxSetHyperlinkEdit & {kind: 'sheet.setHyperlink'})
  | (XlsxDeleteHyperlinkEdit & {kind: 'sheet.deleteHyperlink'})
  | (XlsxMergeCellsEdit & {kind: 'sheet.mergeCells'; metadataPlan?: MetadataPlan})
  | (XlsxUnmergeCellsEdit & {kind: 'sheet.unmergeCells'; metadataPlan?: MetadataPlan})
  | {kind: 'sheet.formulaCacheBindings'; sheetId: string; partPath: string; metadataPlan: MetadataPlan}
  | import('./gridEdits.js').AnalysisCellsEdit
  | import('./gridEdits.js').RecordAppendEdit
  | import('./gridEdits.js').RowCompactionEdit
  | import('./gridEdits.js').PivotDefinitionEdit;
export type FormulaCacheEdit = {
  readonly sheetId: string;
  readonly reference: string;
  readonly result: import('./calculationTypes.js').FormulaValue;
  readonly sourceCache?: {
    key: string;
    formula: XlsxNormalFormulaModel;
    content?: XlsxCellContentModel;
    storageType?: XlsxCellStorageType;
  };
  readonly fieldError?: {field: string; propagated: boolean};
  readonly retireFollower?: boolean;
  readonly dynamicUriEdit?: XlsxDynamicArrayMetadataModel;
  readonly restoreDynamic?: boolean;
  readonly metadataOnly?: boolean;
  readonly arrayFollower?: boolean;
  readonly dynamicRange?: string;
};

export interface SpreadsheetSnapshot {
  readonly kind: 'xlsx.workbook-ast';
  readonly source: import('../ast/packageSource.js').XlsxPackageSource;
  readonly localManualPass?: boolean;
  readonly localManualSheets?: readonly string[];
  readonly relocation?: readonly import('../ast/relocation.js').RelativeBinding[];
  readonly linkIndex?: Pick<import('../ast/packageSource.js').XlsxPackageSource, 'relationships' | 'parts'>;
  readonly parseDiagnostics: readonly ParseDiagnostic[];
  readonly metadataCatalog?: NonNullable<ReturnType<typeof import('./metadata.js').parseXlsxMetadataModel>>;
  readonly paged: boolean;
  readonly modelVersion: 1;
  readonly preview: BookPreview;
  readonly resourcePaths: readonly string[];
  readonly meta: NodeMeta;
  readonly textResources?: ReturnType<typeof import('./worksheetProjection.js').xlsxTextResources>;
  readonly conditionalStyles: readonly ReturnType<typeof import('./styles.js').resolveXlsxDifferentialFormat>[];
  readonly columnDigitWidth: number;
  readonly numberFormatRanges: readonly {
    sheetId: string;
    range: XlsxCellRangeReference;
    format: ReturnType<typeof import('./numberFormat.js').parseXlsxNumberFormat>;
  }[];
  readonly sheetOrderDirty: boolean;
  readonly sharedStringCountsDirty?: boolean;
  readonly dirtyColumnSpans: readonly {sheetId: string; min: number; max: number}[];
  readonly dirtySheetStateIds: readonly string[];
  readonly dirtyWorkbookPropertyFields: readonly ('codeName' | 'defaultThemeVersion')[];
  readonly dirtyWorkbookViewFields: Readonly<Record<string, readonly (keyof BoundWorkbook['views'][number])[]>>;
  readonly dirtyCalculationFields: readonly (keyof BoundWorkbook['calculation'])[];
  readonly dirtyWorksheetPropertyFields: Readonly<Record<string, readonly (keyof XlsxWorksheetPropertiesModel)[]>>;
  readonly dirtyWorksheetViewFields: Readonly<Record<string, {
    sheetId: string;
    workbookViewId: number;
    fields: readonly (keyof XlsxWorksheetViewModel)[];
  }>>;
  readonly dirtyWorksheetFormatFields: Readonly<Record<string, readonly (keyof XlsxWorksheetFormatModel)[]>>;
  readonly gridEdits: readonly GridEdit[];
  readonly formulaCacheEdits: readonly FormulaCacheEdit[];
  readonly rowEdits: readonly XlsxWorksheetRowPropertiesEdit[];
  readonly filterEdits: readonly (import('./filterEditor.js').FilterPlan & {
    sheetId: string;
    tableId?: string;
    database?: {name: string; formula: string};
  })[];
  readonly differentialStyleEdits: readonly {
    index: number;
    style: Parameters<typeof import('./styleEditor.js').appendXlsxConditionalStyle>[2];
  }[];
  readonly validationEdits: readonly {
    edit: (XlsxSetDataValidationEdit & {kind:'sheet.setDataValidation'}) | (XlsxDeleteDataValidationEdit & {kind:'sheet.deleteDataValidation'});
    uid?: string;
  }[];
  readonly conditionalEdits: readonly {edit: import('./conditionalFormattingEditor.js').RuleEdit; uid?: string}[];
  readonly workbook: BoundWorkbook;
  readonly worksheets: ReadonlyMap<string, BoundWorksheet>;
  readonly sharedStrings: readonly XlsxSharedStringItemModel[];
  readonly dirtyNodeIds: readonly string[];
}

export type CalculationContext = import('./formulaInformation.js').XlsxFormulaEnvironment;

export type { FormulaExpression } from './formulaLanguage.js';
