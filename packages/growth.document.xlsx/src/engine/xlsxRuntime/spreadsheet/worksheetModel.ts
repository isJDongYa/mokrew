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
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type {
  XlsxCellContentModel, XlsxDynamicArrayMetadataModel, XlsxMergedCellRangeModel, XlsxMetadataModel,
  XlsxWorksheetCellModel, XlsxWorksheetRowModel, XlsxWorksheetChildKind, XlsxWorksheetChildModel,
  XlsxWorksheetColumnRangeModel, XlsxWorksheetColumnSpanModel, XlsxWorksheetDimensionModel,
  XlsxWorksheetFormatModel, XlsxWorksheetModel, XlsxWorksheetPaneModel, XlsxWorksheetPanePosition,
  XlsxWorksheetPaneState, XlsxWorksheetPropertiesModel,
  XlsxWorksheetSelectionModel, XlsxWorksheetViewKind, XlsxWorksheetViewModel,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { sheetAxes } from '@mokrew/document/sheet-layout';
import { pivotSubtotalSettings } from './pivotSubtotalSettings.js';
import { parseXlsxFormula } from './formulaLanguage.js';
import { parseXlsxNumberFormat } from './numberFormat.js';
import { xlsxCalendarSystem } from './dateSerial.js';
import { displayImageBinding } from '../compatibility/displayImages.js';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { heightAttributes, onLayoutAttribute } from './layoutAttributes.js';
import { OOXML_NAMESPACE, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { hasOpaqueValue } from './opaqueCell.js';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference, } from './cellReference.js';
import { viewCell, viewRange, worksheetSelection } from './worksheetSelection.js';
import { xlsxWorksheetChildOrder, } from './worksheetSchema.js';
import { resolveXlsxCells, resolveXlsxRows } from './worksheetGridXml.js';
import { parseXlsxCellContent, } from './cellContent.js';
import { countXlsxSharedStrings } from './sharedStrings.js';
import { resolveXlsxFormulaGroups, } from './formula.js';
import { parseXlsxDynamicArrayMetadata, } from './formulaMetadata.js';
import { readDataTypeIcons } from './viewDataIcons.js';
import { parseXlsxMetadataModel, resolveXlsxCellMetadata, resolveRichError, } from './metadata.js';
import { parseXlsxWorksheetHyperlinks, } from './hyperlink.js';
import { parseXlsxWorksheetComments, } from './comments.js';
import { parseXlsxWorksheetDataValidations, } from './dataValidation.js';
import { readConsolidation } from './consolidation.js';
import { parseXlsxWorksheetConditionalFormatting, } from './conditionalFormatting.js';
import { parseXlsxWorksheetSparklines, } from './sparkline.js';
import { parseXlsxWorksheetProtection, parseXlsxProtectedRanges, parseXlsxScenarios, parseXlsxCellWatches, parseXlsxIgnoredErrors, } from './worksheetReview.js';
import { parseXlsxPhoneticProperties, } from './richText.js';
import { parseXlsxPageMargins, parseXlsxPageSetup, parseXlsxHeaderFooter, parseXlsxPageBreaks, parseXlsxPrintOptions, } from './worksheetPrint.js';
import { parseXlsxAutoFilter, parseXlsxSortState, } from './filter.js';
import { parseXlsxCustomSheetViews } from './customSheetView.js';
import { parseXlsxWorksheetCustomProperties, } from './customProperty.js';
import { parseXlsxCellSmartTags } from './smartTag.js';
import { parseXlsxWebPublishItems } from './webPublish.js';
import { x14ReviewData } from './worksheetReviewExtensions.js';
import { parseXlsxWorksheetExtensions, } from './worksheetExtension.js';
import { readXlsxRowVisibilitySource } from './rowVisibilitySource.js';
import { parseXlsxWorksheetTables } from './table.js';
import { bindXlsxWorksheetAttachments } from './worksheetAttachments.js';
import { readXlsxWorksheetControls } from './worksheetFormControls.js';
import { parseXlsxWorksheetDrawings, readXlsxWorksheetBackground } from './spreadsheetDrawing.js';
import { parseXlsxThreadedReview } from './threadedComments.js';
import { defaultXlsxStylesModel, parseXlsxStyleColor, resolveXlsxStyleColor, parseXlsxStylesModel, resolveXlsxDifferentialFormat, resolveXlsxNormalFont, resolveXlsxStyle } from './styles.js';
import { parseXlsxThemeModel } from './theme.js';
import { evaluateXlsxNumberFormat, xlsxTemporalFormatKind } from './numberFormat.js';
import { xlsxSerialToDateTime, xlsxSerialToDuration, xlsxIsoDateSerial } from './dateSerial.js';
const ADDITIONAL_CHARACTERISTICS_NAMESPACE = OOXML_NAMESPACE.spreadsheet2010AdditionalCharacteristics;
const REPEATABLE_WORKSHEET_CHILDREN: ReadonlySet<XlsxWorksheetChildKind> = new Set([
    'cols',
    'conditionalFormatting',
]);
export function parseXlsxWorksheetModel(entries: OoxmlArchiveEntries, stableSheetId: string, sharedMetadata?: XlsxMetadataModel, options: {
    workbook?: ReturnType<typeof parseXlsxWorkbookModel>;
    readXmlPart?: (path: string) => OoxmlXmlDocument;
    validateLayout?: boolean;
    inspectMissingArray?: boolean;
} = {}): XlsxWorksheetModel {
    const inspection = inspectXlsxPackage(entries, undefined, options.readXmlPart);
    const workbook = options.workbook ?? parseXlsxWorkbookModel(entries, options);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === stableSheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${stableSheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not have worksheet child grammar: ${sheet.name}`);
    const sourceDocument = options.readXmlPart?.(sheet.partPath) ?? inspectXlsxPartTree(entries, sheet.partPath);
    const sourceRoot = sourceDocument.children.find((node) => node.kind === 'element');
    if (!sourceRoot) throw new Error('Missing XLSX worksheet root: ' + sheet.partPath);
    const opaqueValues = new WeakSet<OoxmlXmlElement>();
    const document = processMarkupCompatibility(sourceDocument, SUPPORTED_XLSX_NAMESPACES, {
        ...(options.validateLayout && { onExtensionAttribute: onLayoutAttribute }),
        onElement(original, projected) {
            if (original.name.localName === 'c' && original.name.namespaceUri === inspection.profile.spreadsheetml
                && hasOpaqueValue(original)) opaqueValues.add(projected);
        },
    });
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const occurrences = new Map<XlsxWorksheetChildKind, number>();
    let previousOrder = -1;
    const children: XlsxWorksheetChildModel[] = [];
    for (const [position, element] of childOoxmlElements(root).entries()) {
        if (element.name.namespaceUri !== inspection.profile.spreadsheetml) {
            if (isMceIgnorableDirectChild(root, element))
                continue;
            throw new Error(`Unsupported direct XLSX worksheet extension element: ${element.name.qualifiedName}`);
        }
        const kind = element.name.localName;
        const order = xlsxWorksheetChildOrder(kind);
        if (order === undefined)
            throw new Error(`Unsupported XLSX worksheet child: ${element.name.localName}`);
        if (order < previousOrder) {
            throw new Error(`XLSX worksheet child order is invalid at ${kind}`);
        }
        previousOrder = order;
        const occurrence = occurrences.get(kind) ?? 0;
        if (occurrence > 0 && !REPEATABLE_WORKSHEET_CHILDREN.has(kind)) {
            throw new Error(`Duplicate XLSX worksheet singleton child: ${kind}`);
        }
        occurrences.set(kind, occurrence + 1);
        children.push(Object.freeze({
            id: `${stableSheetId}:child:${kind}:${occurrence}`,
            kind,
            position,
            occurrence,
            attributes: Object.freeze(Object.fromEntries(element.attributes.map(({ name, value }) => [name.qualifiedName, value]))),
            childElementCount: childOoxmlElements(element).length,
        }));
    }
    if (!occurrences.has('sheetData'))
        throw new Error(`XLSX worksheet sheetData is missing: ${sheet.name}`);
    const sheetCalc = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetCalcPr');
    const properties = parseWorksheetProperties(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetPr'));
    const dimension = parseWorksheetDimension(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'dimension'));
    const sheetViews = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetViews');
    const views = sheetViews
        ? childOoxmlElements(sheetViews, inspection.profile.spreadsheetml, 'sheetView').map((view) => parseWorksheetView(view, stableSheetId, Math.max(1, workbook.views.length), inspection.profile.spreadsheetml))
        : [];
    const workbookViewIds = new Set<number>();
    for (const view of views) {
        if (workbookViewIds.has(view.workbookViewId)) {
            throw new Error(`Duplicate XLSX sheetView workbookViewId: ${view.workbookViewId}`);
        }
        workbookViewIds.add(view.workbookViewId);
    }
    const format = parseWorksheetFormat(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetFormatPr'));
    const protection = parseXlsxWorksheetProtection(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetProtection'));
    const baseProtectedRanges = parseXlsxProtectedRanges(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'protectedRanges'), inspection.profile.spreadsheetml, stableSheetId);
    const scenarios = parseXlsxScenarios(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'scenarios'), inspection.profile.spreadsheetml, stableSheetId);
    const cellWatches = parseXlsxCellWatches(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'cellWatches'), inspection.profile.spreadsheetml, stableSheetId);
    const baseIgnoredErrors = parseXlsxIgnoredErrors(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'ignoredErrors'), inspection.profile.spreadsheetml, stableSheetId);
    const autoFilter = parseXlsxAutoFilter(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'autoFilter'), inspection.profile.spreadsheetml, `${stableSheetId}:auto-filter`);
    const sortState = parseXlsxSortState(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sortState'), inspection.profile.spreadsheetml, `${stableSheetId}:sort-state`);
    const customViews = parseXlsxCustomSheetViews(entries, firstOoxmlElement(root, inspection.profile.spreadsheetml, 'customSheetViews'), {
        namespaceUri: inspection.profile.spreadsheetml,
        stableSheetId,
        worksheetPart: sheet.partPath,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
        workbookViewGuids: new Set(workbook.customWorkbookViews.map(({ guid }) => guid.toUpperCase())),
    });
    const customProperties = parseXlsxWorksheetCustomProperties(entries, firstOoxmlElement(root, inspection.profile.spreadsheetml, 'customProperties'), {
        stableSheetId,
        worksheetPart: sheet.partPath,
        namespaceUri: inspection.profile.spreadsheetml,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
    });
    const smartTags = parseXlsxCellSmartTags(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'smartTags'), inspection.profile.spreadsheetml, stableSheetId, workbook.smartTagTypes);
    const webPublishItems = parseXlsxWebPublishItems(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'webPublishItems'), inspection.profile.spreadsheetml, stableSheetId);
    const extensions = parseXlsxWorksheetExtensions(sourceRoot ?? root, inspection.profile.spreadsheetml, stableSheetId, {entries,inspection});
    const {protectedRanges,ignoredErrors}=x14ReviewData(sourceRoot ?? root,stableSheetId,baseProtectedRanges,baseIgnoredErrors);
    const parsedStyles = parseXlsxStylesModel(entries);
    const styles = parsedStyles?.cellFormats.length ? parsedStyles : defaultXlsxStylesModel();
    const columnRanges: XlsxWorksheetColumnRangeModel[] = [];
    for (const group of childOoxmlElements(root, inspection.profile.spreadsheetml, 'cols')) {
        const columns = childOoxmlElements(group, inspection.profile.spreadsheetml, 'col');
        if (!columns.length) throw new Error(`XLSX cols must contain at least one col: ${sheet.name}`);
        for (const column of columns)
            columnRanges.push(parseColumnRange(column, stableSheetId, columnRanges.length, styles.cellFormats.length));
    }
    const sheetData = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'sheetData');
    const sharedStringCount = countXlsxSharedStrings(entries, inspection.parts.sharedStrings, inspection.profile.spreadsheetml);
    const metadata = sharedMetadata ?? parseXlsxMetadataModel(entries);
    const dynamicArrayMetadata = parseXlsxDynamicArrayMetadata(entries, inspection.parts.metadata, inspection.profile.spreadsheetml, metadata?.indexBase);
    const theme = parseXlsxThemeModel(entries);
    if (!sheetData) throw new Error('Missing XLSX sheetData');
    const grid = parseRows(sheetData, stableSheetId, inspection.profile.spreadsheetml, sharedStringCount, dynamicArrayMetadata, metadata, {
        opaqueValues, ...optionalField('inspectMissingArray', options.inspectMissingArray), styles, theme, columnRanges, dateSystem: xlsxCalendarSystem(workbook), ...optionalField('displayImages', workbook.displayImages),
    });
    const layout = createWorksheetLayout(format, columnRanges, grid.rows, resolveXlsxNormalFont(styles, theme));
    const mergedRanges = parseMergedCellRanges(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'mergeCells'), stableSheetId, inspection.profile.spreadsheetml);
    const phoneticElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'phoneticPr');
    const phoneticProperties = phoneticElement
        ? parseXlsxPhoneticProperties(phoneticElement)
        : undefined;
    const printOptions = parseXlsxPrintOptions(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'printOptions'));
    const pageMargins = parseXlsxPageMargins(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'pageMargins'));
    const pageSetup = parseXlsxPageSetup(entries, firstOoxmlElement(root, inspection.profile.spreadsheetml, 'pageSetup'), {
        worksheetPart: sheet.partPath,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
    });
    const headerFooter = parseXlsxHeaderFooter(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'headerFooter'), inspection.profile.spreadsheetml);
    const rowBreaks = parseXlsxPageBreaks(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'rowBreaks'), inspection.profile.spreadsheetml, stableSheetId, 'row');
    const columnBreaks = parseXlsxPageBreaks(firstOoxmlElement(root, inspection.profile.spreadsheetml, 'colBreaks'), inspection.profile.spreadsheetml, stableSheetId, 'column');
    const hyperlinks = parseXlsxWorksheetHyperlinks(entries, firstOoxmlElement(root, inspection.profile.spreadsheetml, 'hyperlinks'), {
        stableSheetId,
        worksheetPart: sheet.partPath,
        spreadsheetNamespace: inspection.profile.spreadsheetml,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
    });
    const comments = parseXlsxWorksheetComments(entries, {
        stableSheetId,
        worksheetPart: sheet.partPath,
        spreadsheetNamespace: inspection.profile.spreadsheetml,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
        worksheetRoot: root,
    });
    const dataValidations = parseXlsxWorksheetDataValidations(root, stableSheetId, inspection.profile.spreadsheetml, sourceRoot);
    const conditionalFormatting = parseXlsxWorksheetConditionalFormatting(root, stableSheetId, inspection.profile.spreadsheetml);
    // Keep the original source and tint available to subsequent rule edits.
    const visualColor = (color: import('./styles.js').Color) => color.kind === 'rgb' && !color.tint ? color
        : Object.freeze({ ...color, resolvedRgb: resolveXlsxStyleColor(color, theme, styles?.colors).rgb });
    const visualColors = (visual: NonNullable<import('./spreadsheetTypes.js').XlsxConditionalFormattingRuleModel['visual']>) => visual.colors
        ? Object.freeze({ ...visual, colors: Object.freeze(visual.colors.map(visualColor)) })
        : visual.color ? Object.freeze({ ...visual, color: visualColor(visual.color) }) : visual;
    const conditionalFormattingRules = conditionalFormatting.rules.map((rule) => Object.freeze({
        ...rule,
        ...(rule.visual && { visual: visualColors(rule.visual) }),
        ...(rule.dxfId !== undefined ? {
            differentialStyle: resolveXlsxDifferentialFormat(styles, theme, rule.dxfId),
        } : {}),
    }));
    const sparklines = parseXlsxWorksheetSparklines(root, stableSheetId, inspection.profile.spreadsheetml);
    const tables = parseXlsxWorksheetTables(entries, root, {
        stableSheetId,
        namespaceUri: inspection.profile.spreadsheetml,
        worksheetPart: sheet.partPath,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
    });
    const drawingContext: import('./spreadsheetDrawing.js').DrawingContext = {
        stableSheetId, theme,
        spreadsheetNamespace: inspection.profile.spreadsheetml,
        worksheetPart: sheet.partPath,
        relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
        documentRelationshipNamespace: inspection.profile.documentRelationships,
    };
    if (occurrences.has('controls')) {
        drawingContext.formControls=readXlsxWorksheetControls(entries,root,drawingContext,readXlsxPackageGraph(entries));
        // Identity must use the same intrinsic grid when loading and editing,
        // independent of UI zoom and the current device's font substitution.
        let controlGrid: ReturnType<typeof sheetAxes> | undefined;
        if (!format?.zeroHeight) drawingContext.controlGrid=()=>controlGrid??=sheetAxes({
            ...format,rows:[...layout.rows.values()],columns:columnRanges,
        });
    }
    const drawings = parseXlsxWorksheetDrawings(entries, root, drawingContext);
    const attachedControls=new Set(drawings.map(d=>'control' in d ? d.control?.id : undefined));
    const standaloneControls=Array.from(drawingContext.formControls?.values()??[])
        .filter(control=>!attachedControls.has(control.id)).map(control=>({
            id:stableSheetId+':control:'+control.id,kind:'control',name:control.name,control:{...control,readOnly:true},
        }));
    const paperDrawings = parseXlsxWorksheetDrawings(entries, root, drawingContext, 'drawingHF');
    const background = readXlsxWorksheetBackground(entries, root, drawingContext);
    const threadedReview = parseXlsxThreadedReview(entries, {
        stableSheetId,
        workbookPart: inspection.parts.workbook,
        worksheetPart: sheet.partPath,
        legacyComments: comments.comments,
    });
    const filterVisibility = readXlsxRowVisibilitySource(sourceRoot, grid.rows, autoFilter, tables);
    const dataConsolidate = readConsolidation(root);
    return Object.freeze({
        id: sheet.id,
        sheetId: sheet.sheetId,
        name: sheet.name,
        partPath: sheet.partPath,
        properties,
        ...(sheetCalc && { fullCalcOnLoad: booleanAttribute(sheetCalc, 'fullCalcOnLoad', false) }),
        ...(dimension ? { dimension } : {}),
        views: Object.freeze(views),
        ...(format ? { format } : {}),
        ...(protection ? { protection } : {}),
        protectedRanges,
        ...(scenarios ? { scenarios } : {}),
        cellWatches,
        ignoredErrors,
        ...(autoFilter ? { autoFilter } : {}),
        ...(filterVisibility ? { filterVisibility } : {}),
        ...(sortState ? { sortState } : {}),
        ...(dataConsolidate ? { dataConsolidate } : {}),
        customViews,
        customProperties,
        smartTags,
        webPublishItems,
        extensions,
        columnRanges: Object.freeze(columnRanges),
        layout,
        rows: Object.freeze(grid.rows),
        cells: Object.freeze(grid.cells),
        ...(grid.missingArrays && {missingArrays:grid.missingArrays}),
        cellPresentations: grid.presentations,
        mergedRanges,
        ...(phoneticProperties ? { phoneticProperties } : {}),
        ...(printOptions ? { printOptions } : {}),
        ...(pageMargins ? { pageMargins } : {}),
        ...(pageSetup ? { pageSetup } : {}),
        ...(headerFooter ? { headerFooter } : {}),
        ...(rowBreaks ? { rowBreaks } : {}),
        ...(columnBreaks ? { columnBreaks } : {}),
        hyperlinks,
        commentAuthors: comments.authors,
        comments: comments.comments,
        ...(comments.commentsPartPath ? { commentsPartPath: comments.commentsPartPath } : {}),
        ...(comments.legacyDrawingPartPath ? { legacyDrawingPartPath: comments.legacyDrawingPartPath } : {}),
        dataValidationCollections: dataValidations.collections,
        dataValidations: dataValidations.validations,
        conditionalFormattings: conditionalFormatting.formattings,
        conditionalFormattingRules: Object.freeze(conditionalFormattingRules),
        ...optionalField('conditionalFormattingExtensionPriorities', conditionalFormatting.reservedPriorities),
        sparklineGroups: sparklines.groups,
        sparklines: sparklines.sparklines,
        tables,
        ...bindXlsxWorksheetAttachments(entries,root,drawingContext,drawings),
        ...(standaloneControls.length&&{standaloneControls}),
        ...(children.some(item => item.kind === 'drawing' || item.kind === 'drawingHF') && {
            drawingReferences: childOoxmlElements(root, inspection.profile.spreadsheetml)
                .filter(node => ['drawing','drawingHF'].includes(node.name.localName))
                .map(node => getOoxmlAttribute(node, inspection.profile.relationshipAttributes, 'id')),
        }),
        ...(background && { background }),
        ...(paperDrawings.length && { paperDrawings }),
        persons: threadedReview.persons,
        threadedComments: threadedReview.comments,
        reviewConversations: threadedReview.conversations,
        children: Object.freeze(children),
    });
}
function parseMergedCellRanges(container: OoxmlXmlElement | undefined, stableSheetId: string, namespaceUri: string): readonly XlsxMergedCellRangeModel[] {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.some((element) => element.name.namespaceUri !== namespaceUri || element.name.localName !== 'mergeCell')) {
        throw new Error('XLSX mergeCells contains an unsupported child element');
    }
    const rawCount = getOoxmlAttribute(container, undefined, 'count');
    if (rawCount !== undefined) {
        if (!/^\d+$/u.test(rawCount) || Number(rawCount) !== elements.length) {
            throw new Error(`XLSX mergeCells count ${rawCount} does not match ${elements.length} mergeCell elements`);
        }
    }
    const ranges: XlsxMergedCellRangeModel[] = [];
    for (const element of elements) {
        const raw = getOoxmlAttribute(element, undefined, 'ref');
        if (!raw)
            throw new Error('XLSX mergeCell ref is required');
        const range = parseXlsxCellRangeReference(raw);
        if (range.startCell === range.endCell) {
            throw new Error(`XLSX merged-cell range must contain at least two cells: ${range.reference}`);
        }
        const duplicate = ranges.find(({ reference }) => reference === range.reference);
        if (duplicate)
            throw new Error(`Duplicate XLSX merged-cell range: ${range.reference}`);
        const overlap = ranges.find((candidate) => cellRangesOverlap(candidate, range));
        if (overlap) {
            throw new Error(`XLSX merged-cell ranges overlap: ${overlap.reference} and ${range.reference}`);
        }
        ranges.push(Object.freeze({
            id: `${stableSheetId}:merge:${range.reference}`,
            reference: range.reference,
            startCell: range.startCell,
            endCell: range.endCell,
            topLeftCell: range.startCell,
            rowCount: range.end.row - range.start.row + 1,
            columnCount: range.end.column - range.start.column + 1,
        }));
    }
    return Object.freeze(ranges);
}
function cellRangesOverlap(left: Pick<XlsxMergedCellRangeModel, 'reference'>, right: ReturnType<typeof parseXlsxCellRangeReference>): boolean {
    const first = parseXlsxCellRangeReference(left.reference);
    return first.start.column <= right.end.column
        && first.end.column >= right.start.column
        && first.start.row <= right.end.row
        && first.end.row >= right.start.row;
}
function isMceIgnorableDirectChild(worksheet: OoxmlXmlElement, child: OoxmlXmlElement): boolean {
    const namespaceByPrefix = new Map<string, string>();
    const ignorablePrefixes = new Set<string>();
    for (const element of [worksheet, child]) {
        for (const attribute of element.attributes) {
            if (attribute.name.namespaceUri !== OOXML_NAMESPACE.xmlns)
                continue;
            const prefix = attribute.name.qualifiedName === 'xmlns' ? '' : attribute.name.localName;
            namespaceByPrefix.set(prefix, attribute.value);
        }
        for (const prefix of (getOoxmlAttribute(element, OOXML_NAMESPACE.markupCompatibility, 'Ignorable') ?? '').trim().split(/\s+/u).filter(Boolean)) {
            ignorablePrefixes.add(prefix);
        }
    }
    for (const prefix of ignorablePrefixes) {
        if (namespaceByPrefix.get(prefix) === child.name.namespaceUri)
            return true;
    }
    return false;
}
export function parseWorksheetProperties(element: OoxmlXmlElement | undefined): XlsxWorksheetPropertiesModel {
    if (!element)
        return Object.freeze({});
    const syncReference = getOoxmlAttribute(element, undefined, 'syncRef');
    const pageOptions = childOoxmlElements(element, element.name.namespaceUri, 'pageSetUpPr');
    const pageSetup = pageOptions[0];
    if (pageOptions.length > 1 || (pageSetup && childOoxmlElements(pageSetup).length))
        throw new Error('XLSX sheetPr must contain at most one empty pageSetUpPr');
    if (pageSetup && childOoxmlElements(element, element.name.namespaceUri).at(-1) !== pageSetup)
        throw new Error('XLSX sheetPr pageSetUpPr is out of order');
    const tabColor = firstOoxmlElement(element, element.name.namespaceUri, 'tabColor');
    const outline = firstOoxmlElement(element, element.name.namespaceUri, 'outlinePr');
    return Object.freeze({
        ...(tabColor ? { tabColor: parseXlsxStyleColor(tabColor, 'worksheet tab color') } : {}),
        ...(outline ? { applyStyles: booleanAttribute(outline, 'applyStyles', false),
            showOutlineSymbols: booleanAttribute(outline, 'showOutlineSymbols', true),
            summaryBelow: booleanAttribute(outline, 'summaryBelow', true),
            summaryRight: booleanAttribute(outline, 'summaryRight', true) } : {}),
        ...optionalProperty('syncHorizontal', optionalBooleanAttribute(element, 'syncHorizontal')),
        ...optionalProperty('syncVertical', optionalBooleanAttribute(element, 'syncVertical')),
        ...(syncReference === undefined ? {} : {
            syncReference: viewRange(syncReference).reference,
        }),
        ...optionalProperty('transitionEvaluation', optionalBooleanAttribute(element, 'transitionEvaluation')),
        ...optionalProperty('transitionEntry', optionalBooleanAttribute(element, 'transitionEntry')),
        ...optionalProperty('published', optionalBooleanAttribute(element, 'published')),
        ...optionalProperty('codeName', getOoxmlAttribute(element, undefined, 'codeName')),
        ...optionalProperty('filterMode', optionalBooleanAttribute(element, 'filterMode')),
        ...optionalProperty('enableFormatConditionsCalculation', optionalBooleanAttribute(element, 'enableFormatConditionsCalculation')),
        ...(pageSetup ? optionalProperty('autoPageBreaks', optionalBooleanAttribute(pageSetup, 'autoPageBreaks')) : {}),
        ...(pageSetup ? optionalProperty('fitToPage', optionalBooleanAttribute(pageSetup, 'fitToPage')) : {}),
    });
}
function parseWorksheetDimension(element: OoxmlXmlElement | undefined): XlsxWorksheetDimensionModel | undefined {
    if (!element)
        return undefined;
    const raw = getOoxmlAttribute(element, undefined, 'ref');
    if (!raw)
        throw new Error('XLSX worksheet dimension ref is required');
    const range = parseXlsxCellRangeReference(raw);
    return Object.freeze({
        reference: range.reference,
        startCell: range.startCell,
        endCell: range.endCell,
    });
}
export function parseWorksheetView(element: OoxmlXmlElement, stableSheetId: string, workbookViewCount: number, namespaceUri: string): XlsxWorksheetViewModel {
    const workbookViewId = requiredUnsignedInteger(element, 'workbookViewId');
    if (workbookViewId >= workbookViewCount) {
        throw new Error(`XLSX sheetView workbookViewId does not identify a workbook view: ${workbookViewId}`);
    }
    const view = getOoxmlAttribute(element, undefined, 'view') ?? 'normal';
    if (!isWorksheetViewKind(view))
        throw new Error(`XLSX sheet view kind is invalid: ${view}`);
    const topLeftCell = optionalCellReference(element, 'topLeftCell');
    const colorId = optionalUnsignedInteger(element, 'colorId');
    const zoomScale = optionalZoomScale(element, 'zoomScale');
    const zoomScaleNormal = optionalZoomScale(element, 'zoomScaleNormal');
    const zoomScaleSheetLayoutView = optionalZoomScale(element, 'zoomScaleSheetLayoutView');
    const zoomScalePageLayoutView = optionalZoomScale(element, 'zoomScalePageLayoutView');
    const panes = childOoxmlElements(element, namespaceUri, 'pane');
    if (panes.length > 1)
        throw new Error('XLSX sheetView contains duplicate pane elements');
    const pane = panes[0] ? parseXlsxWorksheetPane(panes[0]) : undefined;
    const selections = childOoxmlElements(element, namespaceUri, 'selection').map(parseXlsxWorksheetSelection);
    const selectionPanes = new Set<XlsxWorksheetPanePosition>();
    for (const selection of selections) {
        if (selectionPanes.has(selection.pane)) {
            throw new Error(`Duplicate XLSX selection pane: ${selection.pane}`);
        }
        selectionPanes.add(selection.pane);
    }
    return Object.freeze({
        id: `${stableSheetId}:view:${workbookViewId}`,
        workbookViewId,
        windowProtection: booleanAttribute(element, 'windowProtection', false),
        showFormulas: booleanAttribute(element, 'showFormulas', false),
        showGridLines: booleanAttribute(element, 'showGridLines', true),
        showRowColumnHeaders: booleanAttribute(element, 'showRowColHeaders', true),
        showZeros: booleanAttribute(element, 'showZeros', true),
        rightToLeft: booleanAttribute(element, 'rightToLeft', false),
        tabSelected: booleanAttribute(element, 'tabSelected', false),
        showRuler: booleanAttribute(element, 'showRuler', true),
        showOutlineSymbols: booleanAttribute(element, 'showOutlineSymbols', true),
        defaultGridColor: booleanAttribute(element, 'defaultGridColor', true),
        showWhiteSpace: booleanAttribute(element, 'showWhiteSpace', true),
        showDataTypeIcons: readDataTypeIcons(element),
        ...pivotSubtotalSettings(element),
        view,
        ...(topLeftCell ? { topLeftCell } : {}),
        ...(colorId !== undefined ? { colorId } : {}),
        ...(zoomScale !== undefined ? { zoomScale } : {}),
        ...(zoomScaleNormal !== undefined ? { zoomScaleNormal } : {}),
        ...(zoomScaleSheetLayoutView !== undefined ? { zoomScaleSheetLayoutView } : {}),
        ...(zoomScalePageLayoutView !== undefined ? { zoomScalePageLayoutView } : {}),
        ...(pane ? { pane } : {}),
        selections: Object.freeze(selections),
    });
}
export function parseXlsxWorksheetPane(element: OoxmlXmlElement): XlsxWorksheetPaneModel {
    const xSplit = optionalFiniteNonNegativeNumber(element, 'xSplit');
    const ySplit = optionalFiniteNonNegativeNumber(element, 'ySplit');
    const topLeftCell = optionalCellReference(element, 'topLeftCell');
    const activePane = getOoxmlAttribute(element, undefined, 'activePane') ?? 'topLeft';
    const state = getOoxmlAttribute(element, undefined, 'state') ?? 'split';
    if (!isPanePosition(activePane))
        throw new Error(`XLSX pane activePane is invalid: ${activePane}`);
    if (!isPaneState(state))
        throw new Error(`XLSX pane state is invalid: ${state}`);
    validateFrozenSplits(state, xSplit, ySplit);
    return Object.freeze({
        ...(xSplit !== undefined ? { xSplit } : {}),
        ...(ySplit !== undefined ? { ySplit } : {}),
        ...(topLeftCell ? { topLeftCell } : {}),
        activePane,
        state,
    });
}
export function parseXlsxWorksheetSelection(element: OoxmlXmlElement): XlsxWorksheetSelectionModel {
    const sqref = getOoxmlAttribute(element, undefined, 'sqref');
    const activeCell = getOoxmlAttribute(element, undefined, 'activeCell');
    const activeCellId = optionalUnsignedInteger(element, 'activeCellId');
    const normalized = worksheetSelection(omitUndefined({
        pane: getOoxmlAttribute(element, undefined, 'pane'),
        activeCell, activeCellId, ranges: sqref?.trim().split(/\s+/u),
    }), true);
    if (!sqref?.includes('$') && !activeCell?.includes('$')) return normalized;
    return Object.freeze({ ...normalized, rawSqref: sqref ?? 'A1', rawActiveCell: activeCell });
}
export function parseWorksheetFormat(element: OoxmlXmlElement | undefined): XlsxWorksheetFormatModel | undefined {
    if (!element)
        return undefined;
    const defaultRowHeight = constrainedFiniteNumber(element, 'defaultRowHeight', 0, 409.5, true);
    const defaultColumnWidth = constrainedFiniteNumber(element, 'defaultColWidth', 0, 65_535.999_999, false);
    const dyDescent = namespacedFiniteNumber(element, ADDITIONAL_CHARACTERISTICS_NAMESPACE, 'dyDescent');
    return Object.freeze({
        baseColumnWidth: constrainedUnsignedInteger(element, 'baseColWidth', 255, false) ?? 8,
        ...(defaultColumnWidth !== undefined ? { defaultColumnWidth } : {}),
        ...optionalField('defaultRowHeight', defaultRowHeight),
        ...heightAttributes(booleanAttribute(element, 'customHeight', false), dyDescent),
        zeroHeight: booleanAttribute(element, 'zeroHeight', false),
        thickTop: booleanAttribute(element, 'thickTop', false),
        thickBottom: booleanAttribute(element, 'thickBottom', false),
        outlineLevelRow: constrainedUnsignedInteger(element, 'outlineLevelRow', 7, false) ?? 0,
        outlineLevelColumn: constrainedUnsignedInteger(element, 'outlineLevelCol', 7, false) ?? 0,
    });
}
function parseColumnRange(element: OoxmlXmlElement, stableSheetId: string, index: number, styleCount: number): XlsxWorksheetColumnRangeModel {
    const min = constrainedUnsignedInteger(element, 'min', 16_384, true);
    const max = constrainedUnsignedInteger(element, 'max', 16_384, true);
    if (min === undefined || max === undefined || min < 1 || max < 1 || min > max) {
        throw new Error(`XLSX column range is invalid: ${min}:${max}`);
    }
    const width = constrainedFiniteNumber(element, 'width', 0, 255, false);
    const style = worksheetStyleReference(element, 'style', styleCount);
    return Object.freeze({
        id: `${stableSheetId}:column-range:${index}`,
        min,
        max,
        ...(width !== undefined ? { width } : {}),
        ...style,
        hidden: booleanAttribute(element, 'hidden', false),
        bestFit: booleanAttribute(element, 'bestFit', false),
        customWidth: booleanAttribute(element, 'customWidth', false),
        phonetic: booleanAttribute(element, 'phonetic', false),
        outlineLevel: constrainedUnsignedInteger(element, 'outlineLevel', 7, false) ?? 0,
        collapsed: booleanAttribute(element, 'collapsed', false),
    });
}
function parseRows(sheetData: OoxmlXmlElement, stableSheetId: string, namespaceUri: string, sharedStringCount: number, dynamicArrayMetadata: ReadonlyMap<number, XlsxDynamicArrayMetadataModel>, metadata: XlsxMetadataModel | undefined, styleContext: {
    styles: import('./styles.js').StylesModel;
    theme: ReturnType<typeof parseXlsxThemeModel> | undefined;
    opaqueValues: WeakSet<OoxmlXmlElement>;
    dateSystem: ReturnType<typeof xlsxCalendarSystem>;
    inspectMissingArray?: boolean;
    displayImages?: Parameters<typeof displayImageBinding>[0];
    columnRanges: readonly XlsxWorksheetColumnRangeModel[];
}) {
    const cells: XlsxWorksheetCellModel[] = [], missingArrays: string[] = [];
    const presentations = new Map<string, import('./spreadsheetTypes.js').XlsxCellPresentation>();
    const rows = resolveXlsxRows(sheetData, namespaceUri).map(({ element, index }) => {
        const styleCount = styleContext.styles.cellFormats.length;
        const rowStyle = worksheetStyleReference(element, 's', styleCount);
        const height = constrainedFiniteNumber(element, 'ht', 0, 409.5, false);
        const dyDescent = namespacedFiniteNumber(element, ADDITIONAL_CHARACTERISTICS_NAMESPACE, 'dyDescent');
        for (const cell of resolveXlsxCells(element, index, namespaceUri)) {
            const rawStyleIndex = getOoxmlAttribute(cell.element, undefined, 's');
            const cellStyleIndex = worksheetStyleIndex(rawStyleIndex, styleCount);
            const cellMetadataIndex = optionalUnsignedInteger(cell.element, 'cm');
            const valueMetadataIndex = optionalUnsignedInteger(cell.element, 'vm');
            const dynamicMetadata = cellMetadataIndex === undefined
                ? undefined
                : dynamicArrayMetadata.get(cellMetadataIndex);
            const resolvedMetadata = resolveXlsxCellMetadata(metadata, cellMetadataIndex, valueMetadataIndex);
            const parsedContent = parseXlsxCellContent(cell.element, namespaceUri, sharedStringCount, `${stableSheetId}:cell:${cell.address}:inline`, cell.address, dynamicMetadata, styleContext.dateSystem);
            const missingArray = !!dynamicMetadata && !parsedContent.formula;
            if (missingArray && !styleContext.inspectMissingArray) {
                throw new Error(`XLSX dynamic-array metadata on ${cell.address} requires an array formula`);
            }
            if (missingArray) missingArrays.push(cell.address);
            const rowStyleIndex = rowStyle && booleanAttribute(element, 'customFormat', false) ? rowStyle.styleIndex : undefined;
            const inheritedColumnStyle = columnStyleIndex(styleContext.columnRanges, cell.reference.column);
            const effectiveStyleIndex = cellStyleIndex ?? rowStyleIndex ?? inheritedColumnStyle ?? 0;
            const resolvedStyle = resolveXlsxStyle(styleContext.styles, styleContext.theme, effectiveStyleIndex);
            const styleDiagnostic = rawStyleIndex !== undefined && cellStyleIndex === undefined
                ? Object.freeze({ code:'invalid-style-index', value:rawStyleIndex, styleCount, fallback:effectiveStyleIndex })
                : styleContext.styles.invalidReferences?.get(effectiveStyleIndex);
            const content = resolveRichError(parsedContent.content, resolvedMetadata);
            const displayImage = displayImageBinding(styleContext.displayImages, parsedContent.formula);
            const display = xlsxCellDisplayPresentation(content, resolvedStyle.numberFormat.code, styleContext.dateSystem);
            presentations.set(cell.address, Object.freeze({
                effectiveStyleIndex,
                styleSource: Object.freeze({
                    kind: cellStyleIndex !== undefined ? 'cell' : rowStyleIndex !== undefined ? 'row'
                        : inheritedColumnStyle !== undefined ? 'column' : 'default',
                    ...omitUndefined({cell: cellStyleIndex, row: rowStyleIndex, column: inheritedColumnStyle}),
                }),
                resolvedStyle,
                ...(styleDiagnostic ? { styleDiagnostic } : {}),
                ...display,
            }));
            cells.push(Object.freeze({
                id: `${stableSheetId}:cell:${cell.address}`,
                reference: cell.address,
                row: cell.reference.row,
                column: cell.reference.column,
                ...(cellStyleIndex !== undefined ? { styleIndex: cellStyleIndex } : {}),
                ...(styleDiagnostic ? { styleDiagnostic } : {}),
                ...(cellMetadataIndex !== undefined ? { cellMetadataIndex } : {}),
                ...(valueMetadataIndex !== undefined ? { valueMetadataIndex } : {}),
                ...(resolvedMetadata ? { metadata: resolvedMetadata } : {}),
                ...(displayImage ? { displayImage } : {}),
                phonetic: booleanAttribute(cell.element, 'ph', false),
                storageType: parsedContent.storageType,
                ...(missingArray ? {missingArray:true} : {}),
                ...(styleContext.opaqueValues.has(cell.element) ? {opaqueValue:true,preserveOnSpillClear:true} : {}),
                // An array cache may occupy a cell carrying extension data. Preserve the
                // author-owned shell when the calculated rectangle later contracts.
                ...(cell.element.attributes.some(({name})=>name.namespaceUri && name.namespaceUri!==OOXML_NAMESPACE.xmlns ||
                      !['r','s','t','cm','vm','ph'].includes(name.localName)) ||
                    childOoxmlElements(cell.element).some(e=>e.name.namespaceUri!==namespaceUri ||
                      !['v','f','is'].includes(e.name.localName)) ? {preserveOnSpillClear:true} : {}),
                ...(content ? {content} : {}),
                ...(parsedContent.formula ? { formula: parsedContent.formula } : {}),
            }));
        }
        return Object.freeze({
            id: `${stableSheetId}:row:${index}`,
            index,
            spans: parseColumnSpans(getOoxmlAttribute(element, undefined, 'spans')),
            ...rowStyle,
            customFormat: booleanAttribute(element, 'customFormat', false),
            ...(height !== undefined ? { height } : {}),
            hidden: booleanAttribute(element, 'hidden', false),
            ...heightAttributes(booleanAttribute(element, 'customHeight', false), dyDescent),
            outlineLevel: constrainedUnsignedInteger(element, 'outlineLevel', 7, false) ?? 0,
            collapsed: booleanAttribute(element, 'collapsed', false),
            thickTop: booleanAttribute(element, 'thickTop', false),
            thickBottom: booleanAttribute(element, 'thickBot', false),
            phonetic: booleanAttribute(element, 'ph', false),
        });
    });
    const resolutions = resolveXlsxFormulaGroups(cells);
    const resolvedCells = cells.map((cell) => {
        const resolution = resolutions.get(cell.reference);
        if (!resolution)
            return cell;
        const { formula: _formula, formulaMembership: _membership, ...base } = cell;
        return Object.freeze({
            ...base,
            ...(resolution.formula ? { formula: resolution.formula } : {}),
            ...(resolution.membership ? { formulaMembership: resolution.membership } : {}),
        });
    });
    return Object.freeze({ rows: Object.freeze(rows), cells: Object.freeze(resolvedCells), presentations,
        ...(missingArrays.length && {missingArrays:Object.freeze(missingArrays)}) });
}

function worksheetStyleIndex(raw: string | undefined, styleCount: number) {
    if (raw === undefined || !/^\d+$/u.test(raw.trim())) return undefined;
    const index = Number(raw);
    return Number.isSafeInteger(index) && index < styleCount ? index : undefined;
}

// A dangling row or column index cannot be inherited by its cells. Keep the
// bad reference on that owner, and let valid lower-priority styles apply.
function worksheetStyleReference(element: OoxmlXmlElement, attribute: string, styleCount: number) {
    const value = getOoxmlAttribute(element, undefined, attribute);
    if (value === undefined) return undefined;
    const styleIndex = worksheetStyleIndex(value, styleCount);
    return styleIndex === undefined
        ? { styleDiagnostic: Object.freeze({ code: 'invalid-style-index', value, styleCount }) }
        : { styleIndex };
}

function columnStyleIndex(ranges: readonly XlsxWorksheetColumnRangeModel[], column: number) {
    return ranges.findLast(({ min, max }) => column >= min && column <= max)?.styleIndex;
}

// Numeric caches intentionally contain no number format. Recover a preferred
// format from a literal or a cached text reference without recalculating the
// workbook (in particular, without evaluating volatile or external calls).
export function bindXlsxPreferredFormats(workbook: ReturnType<typeof parseXlsxWorkbookModel>, worksheets: Map<string, import('./spreadsheetTypes.js').BoundWorksheet>, sharedStrings: readonly {text?:string}[], reuse: Pick<Map<string, object>, 'delete'>) {
    const bySheet = new Map<string, Map<string, XlsxCellContentModel | undefined>>();
    const textAt = (sheet: string, ref: string) => {
        const model = worksheets.get(sheet);
        if (!model || model.pages || model.opaqueSource) return;
        if (!bySheet.has(sheet)) bySheet.set(sheet, new Map(model.cells.map((cell) => [cell.reference,cell.content])));
        const content = bySheet.get(sheet)?.get(ref.replaceAll('$','').toUpperCase());
        if (content?.kind === 'sharedString') return sharedStrings[content.index]?.text;
        if (content?.kind === 'inlineString') return content.value.text ?? content.value.runs?.map((run) => run.text).join('');
        if (content?.kind === 'formulaString') return content.value;
        return undefined;
    };
    type FormatSource = (cell: XlsxWorksheetCellModel) => string | undefined;
    const bindings = new Map<string, Map<string, FormatSource>>();
    for (const [id,model] of worksheets) {
        if (model.pages || model.opaqueSource) continue;
        const codes = new Map<string, FormatSource>();
        for (const cell of model.cells) {
            const source = cell.formula?.text;
            if (!source || !/\b(?:FORMATNUMBER|SETNUMBERFORMAT)\s*\(/iu.test(source)) continue;
            try {
                let node = parseXlsxFormula(source);
                while (node.kind === 'group') node = node.expression;
                if (node.kind !== 'call' || !['FORMATNUMBER','SETNUMBERFORMAT'].includes(node.name) || node.arguments.length !== 2) continue;
                const format = itemAt(node.arguments, 1);
                if (format.workbook) continue;
                const sheet = format.sheet ? workbook.sheets.find((s) => s.name.toLowerCase() === format.sheet?.toLowerCase())?.id : id;
                if (sheet===undefined) continue;
                const validated = (code: string | number | boolean | undefined) => {
                    if (typeof code !== 'string') return;
                    try { parseXlsxNumberFormat(code); return code; } catch { return; }
                };
                if (format.kind === 'array') {
                    const rows = format.rows.map(row => row.map(arg => arg.kind === 'text' ? validated(arg.value) : undefined));
                    codes.set(cell.reference,(point) => {
                        const line = rows[rows.length === 1 ? 0 : point.row-cell.row];
                        return line?.[line.length === 1 ? 0 : point.column-cell.column];
                    });
                } else if (format.kind === 'range' && format.start.kind === 'reference' && format.end.kind === 'reference' && !format.start.workbook && !format.end.workbook) {
                    const a = parseXlsxCellReference(format.start.reference.replaceAll('$',''));
                    const b = parseXlsxCellReference(format.end.reference.replaceAll('$',''));
                    codes.set(cell.reference,(point) => {
                        const row = a.row === b.row ? a.row : a.row + point.row - cell.row;
                        const column = a.column === b.column ? a.column : a.column + point.column - cell.column;
                        if (row <= b.row && column <= b.column) return validated(textAt(sheet,formatXlsxCellReference({row,column})));
                        return undefined;
                    });
                } else {
                    const code = validated(format.kind === 'reference' ? textAt(sheet,format.reference) : 'value' in format ? format.value : undefined);
                    codes.set(cell.reference,() => code);
                }
            } catch { /* Keep the original numeric cache until explicit recalculation. */ }
        }
        if (codes.size) bindings.set(id,codes);
    }
    if (!bindings.size) return;
    // Follow only plain cell references. Arithmetic intentionally discards
    // the preference. Traversing edges once also bounds cycles.
    const subscribers = new Map<string, [string, string][]>(), queue: [string, string, string|undefined][] = [];
    for (const [id,model] of worksheets) {
        if (model.pages || model.opaqueSource) continue;
        const codes = bindings.get(id);
        for (const cell of model.cells) {
            if (cell.content?.kind !== 'number') continue;
            const master = cell.formulaMembership?.masterCell ?? cell.reference;
            const getCode = codes?.get(master);
            if (getCode) {
                queue.push([id,cell.reference,getCode(cell)]);
                continue;
            }
            const source = cell.formula?.text;
            if (!source || !/\$?[a-z]{1,3}\$?[1-9]\d*\s*$/iu.test(source)) continue;
            try {
                const node = parseXlsxFormula(source);
                if (node.kind !== 'reference' || node.workbook) continue;
                const owner = node.sheet ? workbook.sheets.find((s) => s.name.toLowerCase() === node.sheet?.toLowerCase())?.id : id;
                const key = owner+'!'+node.reference.replaceAll('$','').toUpperCase();
                if (!subscribers.has(key)) subscribers.set(key,[]);
                subscribers.get(key)?.push([id,cell.reference]);
            } catch { /* leave unsupported formulas untouched */ }
        }
    }
    const formats = new Map<string, Map<string, string | undefined>>();
    for (const [id,ref,code] of queue) {
        if (!formats.has(id)) formats.set(id,new Map<string, string | undefined>());
        formats.get(id)?.set(ref,code);
        const key = id+'!'+ref;
        for (const [target,dest] of subscribers.get(key) ?? []) {
            queue.push([target,dest,code]);
        }
        subscribers.delete(key);
    }
    for (const [id,codes] of formats) {
        const model = worksheets.get(id);
        if (!model || model.pages || model.opaqueSource) continue;
        const presentations = new Map(model.cellPresentations);
        const cells = model.cells.map((cell) => {
            if (cell.content?.kind !== 'number' || !codes.has(cell.reference)) return cell;
            const preferredFormat = codes.get(cell.reference);
            const content = Object.freeze({ kind:'number', value:cell.content.value, ...(preferredFormat !== undefined && {preferredFormat}) });
            const original = presentations.get(cell.reference);
            if (original) {
                const {temporal, ...style} = original;
                const display = xlsxCellDisplayPresentation(content,style.resolvedStyle.numberFormat.code,xlsxCalendarSystem(workbook));
                presentations.set(cell.reference,Object.freeze({...style,...display}));
            }
            return Object.freeze({...cell,content});
        });
        worksheets.set(id,Object.freeze({...model,cells:Object.freeze(cells),cellPresentations:presentations}));
        reuse.delete(id);
    }
}

export function xlsxCellDisplayPresentation(content: {kind:string;value?:unknown;preferredFormat?:string;iso?:string}|undefined, formatCode: string | ReturnType<typeof parseXlsxNumberFormat>, dateSystem: '1900' | '1904' | 'strict1900') {
    if (!content)
        return {};
    if (content.kind === 'number' && typeof content.value==='number') {
        if (content.preferredFormat !== undefined && /^general$/iu.test(typeof formatCode==='object'?formatCode?.source??'General':formatCode??'General'))
            formatCode = content.preferredFormat;
        let numberFormatEvaluation: ReturnType<typeof evaluateXlsxNumberFormat> | undefined;
        try {
            numberFormatEvaluation = evaluateXlsxNumberFormat(content.value, formatCode, { dateSystem });
        } catch (error) {
            // A negative calendar serial is still a valid numeric cell. Keep
            // it editable and use the same raw fallback as the AST reader.
            if (!(error instanceof RangeError) || !/^XLSX date-time serial is outside /u.test(error.message)) throw error;
            numberFormatEvaluation = Object.freeze({kind:'number',sectionIndex:0,text:String(content.value)});
        }
        let temporal: {kind:'time' | 'elapsed' | 'calendar' | 'timeOnly' | 'excel1900LeapDay';
            dateSystem:'1900' | '1904'; serial:number; value:ReturnType<typeof xlsxSerialToDuration> | ReturnType<typeof xlsxSerialToDateTime>} | undefined;
        if (numberFormatEvaluation.kind === 'dateTime') {
            const style = xlsxTemporalFormatKind(formatCode, numberFormatEvaluation.sectionIndex);
            const value = style === 'elapsed' ? xlsxSerialToDuration(content.value) : xlsxSerialToDateTime(content.value,dateSystem);
            const kind = style === 'calendar' && 'kind' in value && value.kind ? value.kind : style;
            temporal = Object.freeze({ kind, dateSystem:dateSystem==='strict1900'?'1900':dateSystem, serial:content.value, value });
        }
        return { displayValue: numberFormatEvaluation.text, numberFormatEvaluation, ...(temporal ? { temporal } : {}) };
    }
    if (content.kind === 'date' && typeof content.iso==='string') {
        const temporal=Object.freeze({kind:'isoDate',iso:content.iso});
        // Keep the ISO value for editing while displaying the chosen calendar format.
        if (dateSystem && formatCode && formatCode!=='General') {
            try {
                const evaluation=evaluateXlsxNumberFormat(xlsxIsoDateSerial(content.iso,dateSystem),formatCode,{dateSystem});
                if (evaluation.kind==='dateTime') return {displayValue:evaluation.text,numberFormatEvaluation:evaluation,temporal};
            } catch (error) {
                // Strict ISO dates may predate a workbook's serial epoch.
                if (!(error instanceof RangeError)) throw error;
            }
        }
        return {displayValue:content.iso,temporal};
    }
    if (content.kind === 'boolean')
        return { displayValue: content.value ? 'TRUE' : 'FALSE' };
    if (content.kind === 'inlineString' || content.kind === 'formulaString') {
        const displayValue = typeof content.value==='string' ? content.value : content.value && typeof content.value==='object'
            && 'text' in content.value && typeof content.value.text==='string' ? content.value.text : undefined;
        return displayValue === undefined ? {} : { displayValue };
    }
    return {};
}

export function createWorksheetLayout(format: XlsxWorksheetFormatModel | undefined, columnRanges: XlsxWorksheetColumnRangeModel[], rows: readonly XlsxWorksheetRowModel[], normalFont: ReturnType<typeof resolveXlsxNormalFont>) {
    const columns = new Map<number, XlsxWorksheetColumnRangeModel & {column:number}>();
    for (const range of columnRanges) {
        for (let column = range.min; column <= range.max; column += 1)
            columns.set(column, Object.freeze({ ...range, column }));
    }
    const rowMap = new Map(rows.map((row) => [row.index, Object.freeze({
        row: row.index,
        height: row.height ?? format?.defaultRowHeight ?? 15,
        hidden: row.hidden,
        outlineLevel: row.outlineLevel,
        collapsed: row.collapsed,
        ...(row.styleIndex !== undefined ? { styleIndex: row.styleIndex } : {}),
    })]));
    return Object.freeze({
        defaultRowHeight: format?.defaultRowHeight ?? 15,
        ...optionalField('defaultColumnWidth', format?.defaultColumnWidth),
        baseColumnWidth: format?.baseColumnWidth ?? 8,
        normalFont,
        rows: rowMap,
        columns,
    });
}
function parseColumnSpans(raw: string | undefined): readonly XlsxWorksheetColumnSpanModel[] {
    if (raw === undefined || !raw.trim())
        return Object.freeze([]);
    return Object.freeze(raw.trim().split(/\s+/u).map((token) => {
        const match = /^(\d+):(\d+)$/u.exec(token);
        if (!match)
            throw new Error(`XLSX row column span is invalid: ${token}`);
        const min = Number(match[1]);
        const max = Number(match[2]);
        if (!Number.isSafeInteger(min) || !Number.isSafeInteger(max) || min < 1 || max > 16_384 || min > max) {
            throw new Error(`XLSX row column span is invalid: ${token}`);
        }
        return Object.freeze({ min, max });
    }));
}
function optionalCellReference(element: OoxmlXmlElement, name: string): string | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? undefined : viewCell(raw);
}
function constrainedUnsignedInteger(element: OoxmlXmlElement, name: string, maximum: number, required: boolean): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined) {
        if (required)
            throw new Error(`XLSX ${name} is required`);
        return undefined;
    }
    const value = parseUnsignedInteger(raw, name);
    if (value > maximum)
        throw new Error(`XLSX ${name} is out of range: ${value}`);
    return value;
}
function constrainedFiniteNumber(element: OoxmlXmlElement, name: string, minimum: number, maximum: number, required: boolean): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined) {
        if (required)
            throw new Error(`XLSX ${name} is required`);
        return undefined;
    }
    const value = Number(raw);
    if (!Number.isFinite(value) || value < minimum || value > maximum) {
        throw new Error(`XLSX ${name} must be between ${minimum} and ${maximum}: ${raw}`);
    }
    return value;
}
function namespacedFiniteNumber(element: OoxmlXmlElement, namespaceUri: string, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, namespaceUri, name)?.trim();
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/u.test(raw) || !Number.isFinite(value)) {
        throw new Error(`XLSX ${name} must be a finite double: ${raw}`);
    }
    return value;
}
function optionalBooleanAttribute(element: OoxmlXmlElement, name: string): boolean | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? undefined : parseBooleanLexical(raw, name);
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? fallback : parseBooleanLexical(raw, name);
}
function parseBooleanLexical(raw: string, name: string): boolean {
    if (raw === '1' || raw === 'true' || raw === 'on')
        return true;
    if (raw === '0' || raw === 'false' || raw === 'off')
        return false;
    throw new Error(`XLSX ${name} boolean is invalid: ${raw}`);
}
function requiredUnsignedInteger(element: OoxmlXmlElement, name: string): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX ${name} is required`);
    return parseUnsignedInteger(raw, name);
}
function optionalUnsignedInteger(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? undefined : parseUnsignedInteger(raw, name);
}
function parseUnsignedInteger(raw: string, name: string): number {
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${name} is out of range: ${raw}`);
    return value;
}
function optionalFiniteNonNegativeNumber(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!Number.isFinite(value) || value < 0) {
        throw new Error(`XLSX ${name} must be a finite non-negative number: ${raw}`);
    }
    return value;
}
function optionalZoomScale(element: OoxmlXmlElement, name: string): number | undefined {
    const value = optionalUnsignedInteger(element, name);
    // §18.3.1.87 permits automatic (0) only for the three saved modes.
    if (value === 0 && name !== 'zoomScale') return value;
    if (value !== undefined && (value < 10 || value > 400)) {
        throw new Error(`XLSX ${name} zoom scale must be between 10 and 400: ${value}`);
    }
    return value;
}
function validateFrozenSplits(state: XlsxWorksheetPaneState, xSplit: number | undefined, ySplit: number | undefined): void {
    if (state === 'split')
        return;
    if (xSplit !== undefined && !Number.isSafeInteger(xSplit)) {
        throw new Error(`XLSX frozen pane xSplit must be an integer: ${xSplit}`);
    }
    if (ySplit !== undefined && !Number.isSafeInteger(ySplit)) {
        throw new Error(`XLSX frozen pane ySplit must be an integer: ${ySplit}`);
    }
}
function isPanePosition(value: string): value is XlsxWorksheetPanePosition {
    return value === 'topLeft' || value === 'topRight' || value === 'bottomLeft' || value === 'bottomRight';
}
function isPaneState(value: string): value is XlsxWorksheetPaneState {
    return value === 'split' || value === 'frozen' || value === 'frozenSplit';
}
function isWorksheetViewKind(value: string): value is XlsxWorksheetViewKind {
    return value === 'normal' || value === 'pageBreakPreview' || value === 'pageLayout';
}
function optionalProperty<Key extends string, Value>(key: Key, value: Value | undefined): { [K in Key]?: Value } {
    const property: Partial<Record<Key, Value>> = {};
    if (value !== undefined) property[key] = value;
    return property;
}
