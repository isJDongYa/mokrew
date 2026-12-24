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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { OfficeSpreadsheetCell, OfficeSpreadsheetComment, OfficeSpreadsheetConditionalFormattingRule, OfficeSpreadsheetDataValidation, OfficeSpreadsheetHyperlink, OfficeSpreadsheetSparklineGroup, XlsxSparklineColor, XlsxWorksheetCellModel, XlsxWorksheetModel, XlsxWorksheetDrawing, XlsxCellPresentation, XlsxSharedStringItemModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, Relationship, XmlNode } from '@mokrew/document/opc/ooxml/index';
import { missingArrayIssue } from './missingArray.js';
import { xlsxCalendarSystem } from './dateSerial.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { xlsxCellDisplayPresentation } from './worksheetModel.js';
import { xlsxThreadPlaceholderId } from './comments.js';
import { defaultXlsxStylesModel, parseXlsxStyleColor, parseXlsxStylesModel, tableStyleCascade, resolveXlsxStyle, resolveXlsxStyleColor, resolveXlsxTableStyle } from './styles.js';
import { parseXlsxThemeModel } from './theme.js';
import { evaluateXlsxNumberFormat } from './numberFormat.js';
import { diagnoseXlsxFormula } from './formulaLanguage.js';
import { previewConditionalVisual, applyConditionalFormattingToCells, previewDifferentialStyle, previewTextDetails, previewCellStyle, previewDataType, fallbackText, parseSpreadsheetMerge, parseSpreadsheetRange, parseSpreadsheetCellReference, projectWorksheetHyperlinks } from './cellPresentation.js';

import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parsePositiveInteger } from '@mokrew/document/opc/projection/pathUtils';
import { findDescendant, getAttribute, getChild, getChildren, getRelationshipId, localName, parseRelationships, projectOoxmlXmlDocument, textContent } from '@mokrew/document/opc/projection/xml';
type ReadXml = (path: string) => ReturnType<typeof parseOoxmlXml>;
type RegisterImage = (path: string) => string | undefined;
type ParsedBook = ReturnType<typeof parseXlsxWorkbookModel>;
type SheetInfo = ParsedBook['sheets'][number] & {chartDrawings?: readonly XlsxWorksheetDrawing[]};
type Workbook = Omit<ParsedBook, 'sheets'> & {sheets: readonly SheetInfo[]};
export type PreviewWorksheet = XlsxWorksheetModel & {
    opaqueSource?: false;
    properties: XlsxWorksheetModel['properties'] & { tabColor?: ReturnType<typeof parseXlsxStyleColor> };
};
export type OpaqueSource = {
    opaqueSource: true;
    id: string;
    sheetId: number;
    name: string;
    partPath: string;
    cells: readonly [];
    rows: readonly [];
};
type PreviewPackage = Parameters<typeof parseRelationships>[0];
type TextResources = ReturnType<typeof xlsxTextResources>;
type DrawingTree = import('./worksheetDrawingSource.js').DrawingSourceTree;
type DrawingPreview = Omit<DrawingTree, 'children' | 'image'> & {
    children?: DrawingPreview[];
    crop?: NonNullable<DrawingTree['image']>['crop'];
    resourceId?: string;
    resourceDiagnostic?: XlsxWorksheetDrawing['resourceDiagnostic'];
};

interface SheetOptions {
    id: string;
    name: string;
    position: number;
    state: string;
    kind?: Workbook['sheets'][number]['kind'];
    sheetId?: number | null;
    strict: boolean;
    relationshipNamespace: string;
    sharedStrings: readonly XlsxSharedStringItemModel[];
    textResources: TextResources;
    worksheetModel?: PreviewWorksheet;
    background?: XlsxWorksheetModel['background'];
    drawings?: readonly XlsxWorksheetDrawing[];
    tabColor?: ReturnType<typeof parseXlsxStyleColor>;
    addResource: RegisterImage;
    readXmlPart?: ReadXml;
    conditionalDateSystem: ReturnType<typeof xlsxCalendarSystem>;
    refreshDateSystem?: ReturnType<typeof xlsxCalendarSystem>;
    advancedData?: Workbook['advancedData'];
}

function drawingSource(tree: DrawingTree, addResource: RegisterImage): DrawingPreview {
    if(tree.children)return {...tree,children:tree.children.map(child=>drawingSource(child,addResource))};
    if(!tree.image)return tree;
    const {image,...member}=tree;
    return {...member,...optionalField('crop', image.crop),...('resourceDiagnostic' in image && image.resourceDiagnostic ? {resourceDiagnostic:image.resourceDiagnostic}
        : image.resourcePartPath?optionalField('resourceId', addResource(image.resourcePartPath)):{})};
}

export type ProjectedSheet = ReturnType<typeof parseWorksheet>;
export function parseWorksheet(pkg: PreviewPackage, worksheetPartPath: string, options: SheetOptions) {
    const worksheetDocument = parseXlsxSemanticPart(pkg, worksheetPartPath, options.readXmlPart);
    const paperImages = readSpreadsheetPaperImages(pkg, worksheetPartPath, worksheetDocument, options.addResource, options.relationshipNamespace);
    const picture = options.background;
    const backgroundResourceId = picture && !picture.resourceDiagnostic && picture.resourcePartPath
        ? options.addResource(picture.resourcePartPath) : undefined;
    const sheetData = options.kind === 'worksheet' ? findDescendant(worksheetDocument, 'sheetData') : undefined;
    const merges = getChildren(findDescendant(worksheetDocument, 'mergeCells'), 'mergeCell')
        .map((mergeNode) => parseSpreadsheetMerge(getAttribute(mergeNode, 'ref') ?? ''))
        .filter(merge => merge !== undefined && merge !== null);
    const mergeByStartCell = new Map(merges.map((merge) => [`${merge.startRow}:${merge.startColumn}`, merge]));
    let maxRow = 0;
    let maxColumn = 0;
    const semanticCells = new Map(options.worksheetModel?.cells.map((cell) => [cell.reference, cell]) ?? []);
    const cellPresentations = options.worksheetModel?.cellPresentations ?? new Map<string, XlsxCellPresentation>();
    const semanticHyperlinks = options.worksheetModel?.hyperlinks ?? [];
    const hyperlinks: OfficeSpreadsheetHyperlink[] = projectWorksheetHyperlinks(semanticHyperlinks);
    const threadIds = new Set((options.worksheetModel?.reviewConversations ?? [])
        .map(conversation => itemAt(conversation.messages, 0).id.toUpperCase()));
    const threadLayouts = new Map<string,Pick<OfficeSpreadsheetComment,'ref'|'visible'|'anchor'> & {id:string}>();
    for (const note of options.worksheetModel?.comments ?? []) {
        const rootId = xlsxThreadPlaceholderId(note.author.name);
        if (!rootId || !threadIds.has(rootId) || threadLayouts.has(rootId)) continue;
        threadLayouts.set(rootId, { id: note.id, ref: note.reference,
            visible: note.presentation.kind === 'vml-note' && note.presentation.visible,
            ...(note.presentation.kind === 'vml-note' ? {anchor: note.presentation.anchor} : {}) });
    }
    const comments: OfficeSpreadsheetComment[] = (options.worksheetModel?.comments ?? [])
        .filter(comment => !threadIds.has(xlsxThreadPlaceholderId(comment.author.name) ?? '')).map((comment) => ({
        id: comment.id,
        ref: comment.reference,
        ...(xlsxThreadPlaceholderId(comment.author.name)
            ? { author: '', threadFallback: true, readOnly: true } : { author: comment.author.name }),
        text: comment.text.text,
        richText: comment.text.kind === 'rich',
        visible: comment.presentation.kind === 'vml-note' && comment.presentation.visible,
        ...(comment.presentation.kind === 'vml-note' ? { anchor: comment.presentation.anchor } : {}),
    }));
    const dataValidations: OfficeSpreadsheetDataValidation[] = (options.worksheetModel?.dataValidations ?? [])
        .map((validation) => ({
        id: validation.id,
        source: validation.source,
        ranges: [...validation.ranges],
        type: validation.type,
        errorStyle: validation.errorStyle,
        imeMode: validation.imeMode,
        operator: validation.operator,
        allowBlank: validation.allowBlank,
        showDropDown: validation.showDropDown,
        showInputMessage: validation.showInputMessage,
        showErrorMessage: validation.showErrorMessage,
        ...(validation.errorTitle !== undefined ? { errorTitle: validation.errorTitle } : {}),
        ...(validation.error !== undefined ? { error: validation.error } : {}),
        ...(validation.promptTitle !== undefined ? { promptTitle: validation.promptTitle } : {}),
        ...(validation.prompt !== undefined ? { prompt: validation.prompt } : {}),
        ...(validation.formula1 !== undefined ? { formula1: validation.formula1 } : {}),
        ...(validation.formula2 !== undefined ? { formula2: validation.formula2 } : {}),
        ...(validation.listText !== undefined ? { listText: validation.listText } : {}),
        ...(validation.uid !== undefined ? { uid: validation.uid } : {}),
        ...(validation.referenceState !== undefined ? { referenceState: { ...validation.referenceState } } : {}),
    }));
    const conditionalFormattingRules: OfficeSpreadsheetConditionalFormattingRule[] = (options.worksheetModel?.conditionalFormattingRules ?? []).map((rule) => ({
        id: rule.id,
        formattingId: rule.formattingId,
        ranges: [...rule.ranges],
        pivot: rule.pivot,
        ...(rule.type !== undefined ? { type: rule.type } : {}),
        priority: rule.priority,
        ...(rule.dxfId !== undefined ? { dxfId: rule.dxfId } : {}),
        stopIfTrue: rule.stopIfTrue,
        aboveAverage: rule.aboveAverage,
        percent: rule.percent,
        bottom: rule.bottom,
        ...(rule.operator !== undefined ? { operator: rule.operator } : {}),
        ...(rule.text !== undefined ? { text: rule.text } : {}),
        ...(rule.timePeriod !== undefined ? { timePeriod: rule.timePeriod } : {}),
        ...(rule.rank !== undefined ? { rank: rule.rank } : {}),
        ...(rule.stdDev !== undefined ? { stdDev: rule.stdDev } : {}),
        equalAverage: rule.equalAverage,
        formulas: [...rule.formulas],
        ...(rule.visualRuleKind !== undefined ? { visualRuleKind: rule.visualRuleKind } : {}),
        ...(rule.visual !== undefined ? { visual: previewConditionalVisual(rule.visual) } : {}),
        ...(rule.differentialStyle !== undefined ? { differentialStyle: rule.differentialStyle } : {}),
    }));
    const sparklineColor = (color: XlsxSparklineColor) => {
        const source:import('./styles.js').Color|undefined = color.rgb !== undefined ? { kind: 'rgb', rgb: color.rgb }
            : color.theme !== undefined && color.theme < 12 ? { kind: 'theme', index: color.theme }
            : color.indexed !== undefined ? { kind: 'indexed', index: color.indexed } : undefined;
        return source && resolveXlsxStyleColor({ ...source, ...optionalField('tint', color.tint) },
            options.textResources?.theme, options.textResources?.styles?.colors).rgb;
    };
    const semanticSparklines = options.worksheetModel?.sparklines ?? [];
    const sparklineGroups: OfficeSpreadsheetSparklineGroup[] = (options.worksheetModel?.sparklineGroups ?? []).map((group) => ({
        id: group.id,
        ...(group.uid !== undefined ? { uid: group.uid } : {}),
        type: group.type,
        ...(group.manualMax !== undefined ? { manualMax: group.manualMax } : {}),
        ...(group.manualMin !== undefined ? { manualMin: group.manualMin } : {}),
        lineWeight: group.lineWeight,
        dateAxis: group.dateAxis,
        ...(group.dateAxisFormula !== undefined ? { dateAxisFormula: group.dateAxisFormula } : {}),
        displayEmptyCellsAs: group.displayEmptyCellsAs,
        markers: group.markers,
        high: group.high,
        low: group.low,
        first: group.first,
        last: group.last,
        negative: group.negative,
        displayXAxis: group.displayXAxis,
        displayHidden: group.displayHidden,
        minAxisType: group.minAxisType,
        maxAxisType: group.maxAxisType,
        rightToLeft: group.rightToLeft,
        colors: Object.fromEntries(Object.entries(group.colors).map(([role, color]) => [role, { ...color }])),
        resolvedColors: Object.fromEntries(Object.entries(group.colors).map(([role, color]) => [role, sparklineColor(color)])),
        sparklines: semanticSparklines.filter(({ groupId }) => groupId === group.id).map((sparkline) => ({
            id: sparkline.id,
            ...(sparkline.dataFormula !== undefined ? { dataFormula: sparkline.dataFormula } : {}),
            targetCell: sparkline.targetCell,
            ...(sparkline.referenceState ? { referenceState: { ...sparkline.referenceState } } : {}),
        })),
    }));
    const showDataTypeIcons = options.worksheetModel?.views[0]?.showDataTypeIcons ?? true;
    const rows = getChildren(sheetData, 'row').map((rowNode) => {
        const rowIndex = parsePositiveInteger(getAttribute(rowNode, 'r')) ?? 0;
        maxRow = Math.max(maxRow, rowIndex);
        const cells = getChildren(rowNode, 'c').flatMap((cellNode) => {
            const reference = getAttribute(cellNode, 'r') ?? '';
            const parsedCell = parseSpreadsheetCell(cellNode, options, rowIndex, semanticCells.get(reference), cellPresentations.get(reference), showDataTypeIcons);
            if (!parsedCell) {
                return [];
            }
            const merge = mergeByStartCell.get(`${parsedCell.row}:${parsedCell.column}`);
            if (merge) {
                parsedCell.colSpan = merge.endColumn - merge.startColumn + 1;
                parsedCell.rowSpan = merge.endRow - merge.startRow + 1;
            }
            const hyperlink = hyperlinks.find((candidate) => parsedCell.row >= candidate.startRow
                && parsedCell.row <= candidate.endRow && parsedCell.column >= candidate.startColumn
                && parsedCell.column <= candidate.endColumn);
            if (hyperlink)
                parsedCell.hyperlink = hyperlink;
            maxColumn = Math.max(maxColumn, parsedCell.column);
            return [parsedCell];
        });
        return {
            index: rowIndex,
            cells,
        };
    });
    for (const merge of merges) {
        maxRow = Math.max(maxRow, merge.endRow);
        maxColumn = Math.max(maxColumn, merge.endColumn);
    }
    const tables = (options.worksheetModel?.tables ?? []).map(table => ({
        id: table.id, name: table.name, displayName: table.displayName, range: table.range,
        headerRowCount: table.headerRowCount, totalsRowCount: table.totalsRowCount, totalsRowShown: table.totalsRowShown,
        autoFilter: table.autoFilter, ...optionalField('filter', table.filter), ...optionalField('sortState', table.sortState), columns: table.columns.map((column) => ({ ...column })),
        ...(table.style ? { style: { ...table.style }, styleRegions: resolveXlsxTableStyle(options.textResources.styles,
            options.textResources.theme, table.style.name, false) } : {}),
    }));
    const pivotTables = (options.advancedData?.pivotTables ?? []).filter(({ sourcePart }) => sourcePart === worksheetPartPath)
        .map((pivot) => ({ ...pivot, ...(pivot.style?.name ? { styleRegions: resolveXlsxTableStyle(options.textResources.styles,
            options.textResources.theme, pivot.style.name, true) } : {}) }));
    applyStructuredTableStyles(rows, tables, pivotTables, options.textResources.styles);
    // Refresh and expansion may materialize new cells with no explicit style.
    for(const pivot of pivotTables) {
        if (!pivot.location) continue;
        const area=parseSpreadsheetRange(pivot.location.reference);
        const measure=pivot.dataFields?.length===1 && pivot.dataFields[0];
        const format=measure && measure.numberFormatId!==undefined && new Map([[1,'0'],[2,'0.00'],[3,'#,##0'],[4,'#,##0.00'],[9,'0%'],[10,'0.00%']]).get(measure.numberFormatId);
        if(!area || !format) continue;
        for(const row of rows) {
            if(row.index<area.startRow+pivot.location.firstDataRow || row.index>area.endRow) continue;
            for(const cell of row.cells) {
                if(cell.column<area.startColumn+pivot.location.firstDataColumn || cell.column>area.endColumn ||
                    cell.textKind!=='number' || !Number.isFinite(Number(cell.rawValue))) continue;
                cell.value=evaluateXlsxNumberFormat(Number(cell.rawValue),format).text;
                cell.style={...cell.style,numberFormat:format};
            }
        }
    }
    applyConditionalFormattingToCells(rows, conditionalFormattingRules, undefined, undefined, undefined, options.conditionalDateSystem);
    const dimension = getAttribute(findDescendant(worksheetDocument, 'dimension'), 'ref');
    const dimensionRange = dimension ? parseSpreadsheetRange(dimension) : null;
    if (dimensionRange) {
        maxRow = Math.max(maxRow, dimensionRange.endRow);
        maxColumn = Math.max(maxColumn, dimensionRange.endColumn);
    }
    return {
        id: options.id,
        ...(options.sheetId !== undefined ? { sheetId: options.sheetId } : {}),
        name: options.name,
        position: options.position,
        state: options.state,
        ...optionalField('kind', options.kind),
        ...(options.tabColor ? { tabColor: options.tabColor,
            tabColorRgb: resolveXlsxStyleColor(options.tabColor, options.textResources.theme, options.textResources.styles.colors).rgb } : {}),
        partPath: worksheetPartPath,
        ...(backgroundResourceId ? { backgroundResourceId } : {}),
        maxRow,
        maxColumn,
        showDataTypeIcons,
        ...(options.worksheetModel?.layout ? {
            layout: {
                defaultRowHeight: options.worksheetModel.layout.defaultRowHeight,
                ...optionalField('defaultColumnWidth', options.worksheetModel.layout.defaultColumnWidth),
                baseColumnWidth: options.worksheetModel.layout.baseColumnWidth,
                rows: [...options.worksheetModel.layout.rows.values()].map((row) => ({ ...row })),
                columns: options.worksheetModel.columnRanges.map((column) => ({ ...column })),
            },
        } : {}),
        ...(options.worksheetModel?.phoneticProperties
            ? { phoneticProperties: { ...options.worksheetModel.phoneticProperties } }
            : {}),
        ...(options.worksheetModel?.protection
            ? { protection: options.worksheetModel.protection }
            : {}),
        protectedRanges: options.worksheetModel?.protectedRanges ?? [],
        ...(options.worksheetModel?.scenarios
            ? { scenarios: options.worksheetModel.scenarios }
            : {}),
        cellWatches: options.worksheetModel?.cellWatches ?? [],
        ignoredErrors: options.worksheetModel?.ignoredErrors ?? [],
        ...(options.worksheetModel?.autoFilter ? { autoFilter: options.worksheetModel.autoFilter } : {}),
        ...(options.worksheetModel?.sortState ? { sortState: options.worksheetModel.sortState } : {}),
        customViews: options.worksheetModel?.customViews ?? [],
        customProperties: options.worksheetModel?.customProperties ?? [],
        smartTags: options.worksheetModel?.smartTags ?? [],
        webPublishItems: options.worksheetModel?.webPublishItems ?? [],
        ...(options.worksheetModel?.printOptions || options.worksheetModel?.pageMargins
            || options.worksheetModel?.pageSetup || options.worksheetModel?.headerFooter
            || options.worksheetModel?.rowBreaks || options.worksheetModel?.columnBreaks
            ? {
                printSettings: {
                    ...(options.worksheetModel.printOptions
                        ? { options: { ...options.worksheetModel.printOptions } }
                        : {}),
                    ...(options.worksheetModel.pageMargins
                        ? { margins: { ...options.worksheetModel.pageMargins } }
                        : {}),
                    ...(options.worksheetModel.pageSetup
                        ? {
                            pageSetup: {
                                ...options.worksheetModel.pageSetup,
                                ...(options.worksheetModel.pageSetup.paperHeight
                                    ? { paperHeight: { ...options.worksheetModel.pageSetup.paperHeight } }
                                    : {}),
                                ...(options.worksheetModel.pageSetup.paperWidth
                                    ? { paperWidth: { ...options.worksheetModel.pageSetup.paperWidth } }
                                    : {}),
                            },
                        }
                        : {}),
                    ...(paperImages.length ? { paperImages } : {}),
                    ...(options.worksheetModel.headerFooter
                        ? { headerFooter: options.worksheetModel.headerFooter }
                        : {}),
                    ...(options.worksheetModel.rowBreaks
                        ? { rowBreaks: options.worksheetModel.rowBreaks }
                        : {}),
                    ...(options.worksheetModel.columnBreaks
                        ? { columnBreaks: options.worksheetModel.columnBreaks }
                        : {}),
                },
            }
            : {}),
        rows,
        merges,
        hyperlinks,
        comments,
        dataValidations,
        conditionalFormattingRules,
        sparklineGroups,
        tables,
        drawings: (options.drawings ?? []).filter((drawing) => !drawing.hidden).map((drawing) => ({
            id: drawing.id, kind: drawing.kind, name: drawing.name, anchor: drawing.anchor,
            anchorSource: drawing.anchorSource,
            ...(drawing.rotation===undefined ? {} : {rotation:drawing.rotation}),
            ...(drawing.alt ? { alt: drawing.alt } : {}),
            ...(drawing.title ? { title: drawing.title } : {}),
            ...(drawing.kind==='shape' && drawing.tree?.emptyGeometry && {emptyGeometry:true}),
            ...(drawing.tree ? { tree: drawingSource(drawing.tree,options.addResource) } : {}),
            ...(drawing.lockedCanvas ? { lockedCanvas:true } : {}),
            ...(drawing.control ? { control:{...drawing.control,label:drawing.control.name || drawing.tree?.text || drawing.name} } : {}),
            ...('crop' in drawing && drawing.crop ? { crop: drawing.crop } : {}),
            ...('attachmentPartPath' in drawing && drawing.attachmentPartPath ? { attachment: { name:drawing.name,kind:'embedded-package' } } : {}),
            ...(drawing.camera ? { camera:drawing.camera } : {}),
            ...('mimeType' in drawing && drawing.mimeType ? { mimeType: drawing.mimeType } : {}),
            ...(drawing.resourceDiagnostic ? { resourceDiagnostic: drawing.resourceDiagnostic }
                : drawing.resourcePartPath ? { resourceId: options.addResource(drawing.resourcePartPath) } : {}),
            ...('target' in drawing && drawing.target ? { target: drawing.target } : {}),
            ...(drawing.chart ? { chart: drawing.chart } : {}),
            ...('slicerName' in drawing && drawing.slicerName ? { slicerName: drawing.slicerName } : {}),
            ...('timelineName' in drawing && drawing.timelineName ? { timelineName:drawing.timelineName } : {}),
        })),
        review: {
            ...(options.strict ? {layoutReadOnly:true} : {}),
            classicComments: comments,
            conversations: (options.worksheetModel?.reviewConversations ?? []).map((conversation) => ({
                id: conversation.id, ...optionalField('reference', conversation.reference), done: conversation.done,
                ...optionalField('noteLayout', threadLayouts.get(itemAt(conversation.messages, 0).id.toUpperCase())),

                messages: conversation.messages.map((message) => ({
                    id: message.id, text: message.text, done: message.done,
                    ...(message.parentId ? { parentId: message.parentId } : {}),
                    ...(message.createdAt ? { createdAt: message.createdAt } : {}),
                    author: { displayName: message.author.displayName },
                })),
            })),
            ...(options.worksheetModel?.protection ? { protection: options.worksheetModel.protection } : {}),
            protectedRanges: options.worksheetModel?.protectedRanges ?? [],
        },
        pivotTables,
        queryTables: (options.advancedData?.queryTables ?? []).filter(({ sourcePart }) => sourcePart === worksheetPartPath),
    };
}

function readSpreadsheetPaperImages(pkg: PreviewPackage, worksheet: string, worksheetDocument: XmlNode | null, addResource: RegisterImage, namespace: string) {
    const relations = parseRelationships(pkg, worksheet);
    const images: {
        position: 'left'|'center'|'right'; section: 'header'|'footer'; variant: 'odd'|'even'|'first'; identity?: string;
        partPath: string; imagePartPath: string; resourceId: string;
        width?: number; height?: number; consumesPictureToken: boolean;
    }[] = [];
    function append(slot: string, identity: string | undefined, partPath: string, originalRelations: Map<string, Relationship>, link: string | undefined, width: number | undefined, height: number | undefined, consumesPictureToken: boolean) {
        const relation = link && originalRelations.get(link);
        if (!relation || relation.targetMode === 'External' || relation.type !== namespace+'/image' || !pkg.hasPart(relation.target)) return;
        const match = /^([LCR])([HF])([OEF])?$/u.exec(slot.toUpperCase());
        if (!match) return;
        const resourceId=addResource(relation.target);
        if (!resourceId) return;
        images.push({ position: match[1] === 'L' ? 'left' : match[1] === 'R' ? 'right' : 'center',
            section: match[2] === 'H' ? 'header' : 'footer', variant: match[3] === 'E' ? 'even' : match[3] === 'F' ? 'first' : 'odd',
            ...optionalField('identity', identity), partPath, imagePartPath: relation.target, resourceId, ...optionalField('width', width), ...optionalField('height', height), consumesPictureToken });
    }
    for (const [element, legacy] of [['drawingHF', false], ['legacyDrawingHF', true]] as const) {
        const reference = findDescendant(worksheetDocument, element);
        const id=getRelationshipId(reference);
        const relation = id && relations.get(id);
        if (!relation || relation.targetMode === 'External' || relation.type !== namespace+(legacy ? '/vmlDrawing' : '/drawing')) continue;
        const drawn = parseXlsxSemanticPart(pkg, relation.target);
        const imageRelationships = parseRelationships(pkg, relation.target);
        const eligible = drawingDescendants(drawn).filter(node => localName(node.name) === (legacy ? 'shape' : 'pic'));
        if (legacy) {
            for (const shape of eligible) {
                const id = getAttribute(shape, 'id');
                if (!id) continue;
                const data = findDescendant(shape, 'imagedata');
                const link = getAttribute(data, 'relid') ?? getRelationshipId(data);
                const style = getAttribute(shape, 'style') ?? '';
                const dimension = (key: string) => {
                    const size = new RegExp(`(?:^|;)\\s*${key}:([\\d.]+)(pt|px|in|cm|mm)`, 'iu').exec(style);
                    const factor = new Map([['pt',4/3],['px',1],['in',96],['cm',96/2.54],['mm',96/25.4]]).get(size?.[2]?.toLowerCase()??'');
                    return size && factor ? Number(size[1]) * factor : undefined;
                };
                append(id, id, relation.target, imageRelationships, link, dimension('width'), dimension('height'), true);
            }
        } else {
            const byId = new Map(eligible.map((pic: XmlNode) => [getAttribute(findDescendant(pic, 'cNvPr'), 'id'), pic]));
            for (const side of ['l','c','r']) for (const band of ['h','f']) for (const variant of ['o','e','f']) {
                const slot = side + band + variant;
                const id = getAttribute(reference, slot);
                const pic = byId.get(id);
                if (!pic) continue;
                const blip = findDescendant(pic, 'blip');
                const ext = findDescendant(findDescendant(pic, 'xfrm'), 'ext');
                const size = (key: string) => Number(getAttribute(ext, key)) / 9_525 || undefined;
                append(slot, id, relation.target, imageRelationships, getAttribute(blip, 'embed'), size('cx'), size('cy'), false);
            }
        }
    }
    return images;
}

function drawingDescendants(root: XmlNode | null): XmlNode[] {
    const output: XmlNode[] = [];
    for (const child of getChildren(root)) output.push(child, ...drawingDescendants(child));
    return output;
}

// Project a bounded sample through the same table-style cascade as the grid.
type TableArea = Omit<Parameters<typeof tableStyleCascade>[1], 'totalsRowShown'> & { range: string; totalsRowShown?: boolean };
type StyleRegions = ReturnType<typeof resolveXlsxTableStyle>;
type Pivot = Workbook['advancedData']['pivotTables'][number];
type TableSample = {index:number;cells:{column:number;styleId?:string|number;value:string;style:ReturnType<typeof previewCellStyle>}[]};
type RowStyle = {index: number; cells: (Pick<OfficeSpreadsheetCell, 'column' | 'style'> & {styleId?: string | number})[]};
interface SampleRow { cells: readonly {column: number; styleId?: number | string; value?: unknown}[] }
export function tableStyleSample(table: TableArea, name: string, rows: ReadonlyMap<number, SampleRow>, resources: import('./styles.js').StyleResources) {
    const range = parseSpreadsheetRange(table.range);
    const {styles,theme} = resources;
    const styleRegions = resolveXlsxTableStyle(styles,theme,name,false);
    if (!range || !styleRegions) return {rows:[]};
    const {startRow,startColumn,endRow,endColumn} = range;
    const sample: TableSample[] = [];
    for (let index=startRow; index<=Math.min(startRow+4,endRow); index++) {
        const source = rows.get(index)?.cells ?? [];
        const cells: TableSample['cells'] = [];
        for (let column=startColumn; column<=Math.min(startColumn+3,endColumn); column++) {
            const cell=source.find(c=>c.column===column);
            cells.push({column,...optionalField('styleId', cell?.styleId),value:String(cell?.value??'').slice(0,60),
                style:previewCellStyle(resolveXlsxStyle(styles,theme,Number(cell?.styleId??0)),undefined)});
        }
        sample.push({index,cells});
    }
    applyStructuredTableStyles(sample,[{...table,styleRegions}],[],styles);
    return {rows:sample};
}

function applyStructuredTableStyles(rows: RowStyle[], tables: (TableArea & {styleRegions?: StyleRegions})[], pivots: (Pivot & {styleRegions?: StyleRegions})[], styles: import('./styles.js').StylesModel) {
    const areas = [...tables.map(table => ({ ...table, totalsRowShown: !!table.totalsRowShown, pivot: false })), ...pivots.flatMap(pivot => pivot.location ? [{
        ...pivot, pivot: true, range: pivot.location.reference, headerRowCount: pivot.location.firstDataRow,
        totalsRowCount: Number(pivot.rowGrandTotals), totalsRowShown: !!pivot.rowGrandTotals,
    }] : [])].filter(area => area.styleRegions);
    if (!areas.length) return;
    for (const area of areas) {
        const range = parseSpreadsheetRange(area.range);
        if (!range || !area.styleRegions) continue;
        const overlay = tableStyleCascade(styles, area, range, area.styleRegions.regions);
        for (const row of rows) {
            if (row.index < range.startRow || row.index > range.endRow) continue;
            for (const cell of row.cells) {
                if (cell.column < range.startColumn || cell.column > range.endColumn) continue;
                const format = overlay(row.index,cell.column,Number(cell.styleId ?? 0));
                cell.style = { ...cell.style, ...previewDifferentialStyle(format) };
            }
        }
    }
}
export function parseXlsxSemanticPart(pkg: PreviewPackage, partPath: string, readXmlPart?: ReadXml): XmlNode | null {
    if (!pkg.hasPart(partPath)) return null;
    const tree=readXmlPart?.(partPath);
    const text=tree ? undefined : pkg.readText(partPath);
    const document = tree ?? (text==null ? undefined : parseOoxmlXml(text, partPath));
    if (!document) return null;
    return projectOoxmlXmlDocument(processMarkupCompatibility(document, SUPPORTED_XLSX_NAMESPACES));
}
function parseSpreadsheetCell(cellNode: XmlNode, options: SheetOptions, fallbackRow: number, semanticCell: XlsxWorksheetCellModel | undefined, cellPresentation: Partial<XlsxCellPresentation> | undefined, showDataTypeIcons: boolean): OfficeSpreadsheetCell | null {
    const ref = getAttribute(cellNode, 'r') ?? '';
    const address = parseSpreadsheetCellReference(ref);
    if (!address) {
        return null;
    }
    const rawValue = textContent(getChild(cellNode, 'v'));
    const type = getAttribute(cellNode, 't');
    const formulaNode = getChild(cellNode, 'f');
    // Keep formula bar and audit offsets relative to the same spelling the
    // editor uses. XML whitespace and the reference intersection are distinct.
    const formula = semanticCell?.formula?.text ?? textContent(formulaNode);
    const style = cellPresentation?.resolvedStyle;
    const model = semanticCell?.content;
    // Deferred output projects current AST cells. Their inherited styles
    // remain valid, but cached display values can precede a pending edit.
    if (options.refreshDateSystem && semanticCell && style) {
        cellPresentation = {resolvedStyle:style,...xlsxCellDisplayPresentation(model,style.numberFormat.code,options.refreshDateSystem)};
    }
    const richSource = model?.kind === 'inlineString' ? model.value
        : model?.kind === 'sharedString' ? options.sharedStrings[model.index] : undefined;
    let value = rawValue;
    if (type === 's') {
        value = richSource?.text ?? options.sharedStrings[Number.parseInt(rawValue, 10)]?.text ?? rawValue;
    }
    else if (type === 'inlineStr') {
        const inline = getChild(cellNode, 'is');
        value = richSource?.text ?? getChildren(inline).filter(child => ['r', 't'].includes(localName(child.name))).map(textContent).join('');
    }
    else if (type === 'b') {
        value = rawValue === '1' ? 'TRUE' : 'FALSE';
    }
    const richValue = semanticCell?.metadata?.richValue;
    const cached = richValue?.webImage?.cache;
    const localImage = richValue?.localImage ?? (cached && {...cached,alt:richValue?.webImage?.alt}) ?? semanticCell?.displayImage?.picture;
    const imageResource = localImage ? options.addResource(localImage.partPath) : undefined;
    // A resolved error has a semantic code and a separate legacy cache.
    // Keep the latter in rawValue without presenting it as the current error.
    if (type === 'e' && model?.kind === 'error' && model.fallbackCode === rawValue)
        value = model.code;
    else if (richValue)
        value = richValue.displayText ?? fallbackText(richValue) ?? value;
    const formulaBarValue = formula ? `=${formula}` : value;
    const formulaDiagnostic = formula && !semanticCell?.displayImage?.picture ? diagnoseXlsxFormula(formula) : undefined;
    let format = cellPresentation?.numberFormatEvaluation;
    if (!richValue && ['s', 'inlineStr', 'str'].includes(type??'') && style) {
        format = evaluateXlsxNumberFormat(value, style.numberFormat.code);
        value = format.text;
    } else if (!richValue && cellPresentation?.displayValue !== undefined) value = cellPresentation.displayValue;
    if (semanticCell?.displayImage?.issue==='missing-id') value='#REF!';
    return {
        ref,
        row: address.row || fallbackRow,
        column: address.column,
        value,
        ...previewTextDetails(semanticCell, options.sharedStrings, options.worksheetModel?.phoneticProperties, options.textResources),
        ...(cellPresentation?.temporal ? { temporal:cellPresentation.temporal } : {}),
        ...(style?.cellControl ? {cellControl:{...style.cellControl,checked:model?.kind==='boolean'?model.value:null}} : {}),
        ...(cellPresentation?.styleDiagnostic ? { styleDiagnostic:cellPresentation.styleDiagnostic } : {}),
        ...(semanticCell?.missingArray ? {calculationIssue:missingArrayIssue(options.name,semanticCell)} : {}),
        occupied: !!(semanticCell?.missingArray || semanticCell?.formula || formulaNode || model || getChild(cellNode, 'v') || getChild(cellNode, 'is')),
        ...(rawValue ? { rawValue } : {}),
        ...(formula ? { formula } : {}),
        ...(formulaDiagnostic && !formulaDiagnostic.valid ? { formulaDiagnostic } : {}),
        ...(formulaBarValue ? { formulaBarValue } : {}),
        ...(imageResource && localImage ? { cellImage:{ resourceId:imageResource, alt:localImage.alt ?? '',
            partPath:localImage.partPath, relationshipId:localImage.relationshipId,
            ...(semanticCell?.displayImage?.picture && {displayMode:semanticCell.displayImage.mode}) } }
            : richValue ? { dataType: previewDataType(richValue, showDataTypeIcons) } : {}),
        ...(cellPresentation?.resolvedStyle ? {
            style: previewCellStyle(cellPresentation.resolvedStyle, format),
        } : {}),
        ...(cellPresentation?.effectiveStyleIndex !== undefined ? { styleId: String(cellPresentation.effectiveStyleIndex) }
            : optionalField('styleId', getAttribute(cellNode, 's') || undefined)),
    };
}
export function xlsxTextResources(entries: OoxmlArchiveEntries) {
    return { styles: parseXlsxStylesModel(entries) ?? defaultXlsxStylesModel(), theme: parseXlsxThemeModel(entries) };
}
