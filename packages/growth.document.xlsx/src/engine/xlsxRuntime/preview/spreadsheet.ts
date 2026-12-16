// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/preview/spreadsheet.mjs
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { officePackageFromArchive, readArchiveText } from '@mokrew/document/opc/opc/package';
import { inspectXlsxPackage } from '../spreadsheet/package.js';
import { parseXlsxSharedStringTable } from '../spreadsheet/sharedStrings.js';
import { parseXlsxWorkbookModel } from '../spreadsheet/workbookModel.js';
import { parseXlsxPageSetup, parseXlsxPageMargins, parseXlsxHeaderFooter } from '../spreadsheet/worksheetPrint.js';
import { parseXlsxWorksheetModel,xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';
import { xlsxThreadPlaceholderId } from '../spreadsheet/comments.js';
import { defaultXlsxStylesModel, parseXlsxStyleColor, parseXlsxStylesModel, resolveDifferentialFont, resolveFont,
    resolveXlsxCellFormat, resolveXlsxStyle, resolveXlsxStyleColor, resolveXlsxTableStyle } from '../spreadsheet/styles.js';
import { parseXlsxThemeModel } from '../spreadsheet/theme.js';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { XLSX_FORMULA_FUNCTION_CATALOG, diagnoseXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { previewConditionalVisual, applyConditionalFormattingToCells, previewDifferentialStyle, previewTextDetails, previewCellStyle, previewDataType, fallbackText, parseSpreadsheetMerge, parseSpreadsheetRange, parseSpreadsheetCellReference, projectWorksheetHyperlinks } from '../spreadsheet/cellPresentation.js';
export { applyConditionalFormattingToCells, previewTextDetails, previewCellStyle, previewNumberFormatColor, previewDataType, fallbackText, projectWorksheetHyperlinks } from '../spreadsheet/cellPresentation.js';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { firstOoxmlElement, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxWorksheetDrawings, readXlsxWorksheetBackground } from '../spreadsheet/spreadsheetDrawing.js';
import { parsePositiveInteger } from '@mokrew/document/opc/projection/pathUtils';
import { findDescendant, getAttribute, getChild, getChildren, getRelationshipId, localName, parseRelationships, projectOoxmlXmlDocument, textContent } from '@mokrew/document/opc/projection/xml';
// Resource registrations belong to one projection, not to the package.
const sheetResources = new WeakMap();
export function parseWorkbookPreview(entries, addResource = () => '', parsed = {}) {
    const archive = officePackageFromArchive(entries);
    const pkg = parsed.readXmlPart ? { ...archive, readXmlPart: parsed.readXmlPart } : archive;
    const inspection = inspectXlsxPackage(entries);
    const workbookPart = inspection.parts.workbook;
    const workbookDocument = parseXlsxSemanticPart(pkg, workbookPart, parsed.readXmlPart);
    const workbookRelationships = parseRelationships(pkg, workbookPart);
    const sharedStrings = parsed.sharedStrings ?? parseXlsxSharedStringTable(entries)?.items ?? [];
    const textResources = parsed.textResources ?? xlsxTextResources(entries);
    const workbookModel = parsed.workbookModel ?? parseXlsxWorkbookModel(entries, parsed);
    const sheetNodes = getChildren(findDescendant(workbookDocument, 'sheets'), 'sheet');
    const sheets = sheetNodes.flatMap((sheetNode, position) => {
        const relationshipId = getRelationshipId(sheetNode) ?? '';
        const relationship = workbookRelationships.get(relationshipId);
        if (!relationship?.target) {
            return [];
        }
        const workbookSheet = workbookModel.sheets.find(({ partPath }) => partPath === relationship.target);
        const existing = parsed.reuse?.get(workbookSheet?.id);
        if (existing && sheetResources.has(existing)) {
            for (const path of sheetResources.get(existing)) addResource(path);
            return [existing];
        }
        const worksheetModel = workbookSheet?.kind === 'worksheet'
            ? parsed.worksheets?.get(workbookSheet.id) ?? parseXlsxWorksheetModel(entries, workbookSheet.id, undefined, {
                workbook: workbookModel, readXmlPart: parsed.readXmlPart,
            })
            : undefined;
        if (worksheetModel?.opaqueSource) {
            return [{ ...workbookSheet, maxRow: 0, maxColumn: 0, rows: [],
                diagnostics: ['The worksheet source is preserved as opaque content.'] }];
        }
        const namespace = inspection.profile.spreadsheetml;
        const readSheet = () => parsed.readXmlPart?.(relationship.target)
            ?? parseOoxmlXml(readArchiveText(entries, relationship.target), relationship.target);
        const source = workbookSheet?.kind === 'macroSheet' || worksheetModel ? undefined
            : processMarkupCompatibility(readSheet(), SUPPORTED_XLSX_NAMESPACES).children.find(node => node.kind === 'element');
        const sheetProperties = source && firstOoxmlElement(source, namespace, 'sheetPr');
        const colorNode = sheetProperties && firstOoxmlElement(sheetProperties, namespace, 'tabColor');
        const tabColor = worksheetModel?.properties.tabColor ?? (colorNode ? parseXlsxStyleColor(colorNode, 'sheet tab color') : undefined);
        const drawingContext = workbookSheet && source && {
            stableSheetId: workbookSheet.id, worksheetPart: workbookSheet.partPath,
            spreadsheetNamespace: namespace, relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
        };
        const drawings = workbookSheet?.kind === 'chartSheet' && drawingContext
            ? workbookSheet.chartDrawings ?? parseXlsxWorksheetDrawings(entries, source, drawingContext) : worksheetModel?.drawings;
        const background = drawingContext ? readXlsxWorksheetBackground(entries, source, drawingContext) : worksheetModel?.background;
        const paths = new Set();
        const projected = parseWorksheet(pkg, relationship.target, {
                strict: inspection.profile.conformance === 'strict',
                relationshipNamespace: inspection.profile.documentRelationships,
                id: workbookSheet?.id ?? relationshipId,
                sheetId: workbookSheet?.sheetId ?? parsePositiveInteger(getAttribute(sheetNode, 'sheetId')),
                name: getAttribute(sheetNode, 'name') ?? relationship.target,
                position: workbookSheet?.position ?? position,
                state: workbookSheet?.state ?? getAttribute(sheetNode, 'state') ?? 'visible',
                sharedStrings,
                textResources,
                worksheetModel,
                background,
                drawings,
                kind: workbookSheet?.kind,
                tabColor,
                addResource(path) { paths.add(path); return addResource(path); },
                readXmlPart: parsed.readXmlPart,
                refreshDateSystem: parsed.refreshDisplay ? xlsxCalendarSystem(workbookModel) : undefined,
                advancedData: workbookModel.advancedData,
            });
        if (workbookSheet?.kind === 'chartSheet' && source) {
            const pageSetup = parseXlsxPageSetup(entries, firstOoxmlElement(source, namespace, 'pageSetup'), {
                chartSheet: true, worksheetPart: workbookSheet.partPath,
                relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
                documentRelationshipNamespace: inspection.profile.documentRelationships,
            });
            const margins = parseXlsxPageMargins(firstOoxmlElement(source, namespace, 'pageMargins'));
            const headerFooter = parseXlsxHeaderFooter(firstOoxmlElement(source, namespace, 'headerFooter'), namespace);
            if (pageSetup || margins || headerFooter)
                projected.printSettings = { pageSetup, margins, headerFooter };
        }
        sheetResources.set(projected, paths);
        return [projected];
    });
    return {
        sheets,
        identity: workbookModel.identity,
        documentProperties: workbookModel.documentProperties,
        views: workbookModel.views,
        customWorkbookViews: workbookModel.customWorkbookViews,
        formulaFunctions: XLSX_FORMULA_FUNCTION_CATALOG,
        advancedData: workbookModel.advancedData,
        connections: workbookModel.connections,
        pivotCaches: workbookModel.pivotCaches,
        externalReferences: workbookModel.externalReferences,
        extensions: workbookModel.extensions,
    };
}
function parseWorksheet(pkg, worksheetPartPath, options) {
    const worksheetDocument = parseXlsxSemanticPart(pkg, worksheetPartPath, options.readXmlPart);
    const paperImages = readSpreadsheetPaperImages(pkg, worksheetPartPath, worksheetDocument, options.addResource, options.relationshipNamespace);
    const picture = options.background;
    const backgroundResourceId = picture && !picture.resourceDiagnostic && picture.resourcePartPath
        ? options.addResource(picture.resourcePartPath) : undefined;
    const sheetData = options.kind === 'worksheet' ? findDescendant(worksheetDocument, 'sheetData') : undefined;
    const merges = getChildren(findDescendant(worksheetDocument, 'mergeCells'), 'mergeCell')
        .map((mergeNode) => parseSpreadsheetMerge(getAttribute(mergeNode, 'ref') ?? ''))
        .filter((merge) => Boolean(merge));
    const mergeByStartCell = new Map(merges.map((merge) => [`${merge.startRow}:${merge.startColumn}`, merge]));
    let maxRow = 0;
    let maxColumn = 0;
    const semanticCells = new Map(options.worksheetModel?.cells.map((cell) => [cell.reference, cell]) ?? []);
    const cellPresentations = options.worksheetModel?.cellPresentations ?? new Map();
    const semanticHyperlinks = options.worksheetModel?.hyperlinks ?? [];
    const hyperlinks = projectWorksheetHyperlinks(semanticHyperlinks);
    const threadIds = new Set((options.worksheetModel?.reviewConversations ?? [])
        .map(conversation => conversation.messages[0].id.toUpperCase()));
    const threadLayouts = new Map();
    for (const note of options.worksheetModel?.comments ?? []) {
        const rootId = xlsxThreadPlaceholderId(note.author.name);
        if (!threadIds.has(rootId) || threadLayouts.has(rootId)) continue;
        threadLayouts.set(rootId, { id: note.id, ref: note.reference,
            visible: note.presentation.kind === 'vml-note' && note.presentation.visible,
            ...(note.presentation.kind === 'vml-note' ? {anchor: note.presentation.anchor} : {}) });
    }
    const comments = (options.worksheetModel?.comments ?? [])
        .filter(comment => !threadIds.has(xlsxThreadPlaceholderId(comment.author.name))).map((comment) => ({
        id: comment.id,
        ref: comment.reference,
        ...(xlsxThreadPlaceholderId(comment.author.name)
            ? { author: '', threadFallback: true, readOnly: true } : { author: comment.author.name }),
        text: comment.text.text,
        richText: comment.text.kind === 'rich',
        visible: comment.presentation.kind === 'vml-note' && comment.presentation.visible,
        ...(comment.presentation.kind === 'vml-note' ? { anchor: comment.presentation.anchor } : {}),
    }));
    const dataValidations = (options.worksheetModel?.dataValidations ?? [])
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
    const conditionalFormattingRules = (options.worksheetModel?.conditionalFormattingRules ?? []).map((rule) => ({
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
    const sparklineColor = color => {
        const source = color.rgb !== undefined ? { kind: 'rgb', rgb: color.rgb }
            : color.theme !== undefined && color.theme < 12 ? { kind: 'theme', index: color.theme }
            : color.indexed !== undefined ? { kind: 'indexed', index: color.indexed } : undefined;
        return source && resolveXlsxStyleColor({ ...source, tint: color.tint },
            options.textResources?.theme, options.textResources?.styles?.colors).rgb;
    };
    const semanticSparklines = options.worksheetModel?.sparklines ?? [];
    const sparklineGroups = (options.worksheetModel?.sparklineGroups ?? []).map((group) => ({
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
        autoFilter: table.autoFilter, filter: table.filter, sortState: table.sortState, columns: table.columns.map(column => ({ ...column })),
        ...(table.style ? { style: { ...table.style }, styleRegions: resolveXlsxTableStyle(options.textResources.styles,
            options.textResources.theme, table.style.name, false) } : {}),
    }));
    const pivotTables = (options.advancedData?.pivotTables ?? []).filter(({ sourcePart }) => sourcePart === worksheetPartPath)
        .map(pivot => ({ ...pivot, ...(pivot.style ? { styleRegions: resolveXlsxTableStyle(options.textResources.styles,
            options.textResources.theme, pivot.style.name, true) } : {}) }));
    applyStructuredTableStyles(rows, tables, pivotTables, options.textResources.styles);
    // Refresh and expansion may materialize new cells with no explicit style.
    for(const pivot of pivotTables) {
        const area=pivot.location && parseSpreadsheetRange(pivot.location.reference);
        const measure=pivot.dataFields?.length===1 && pivot.dataFields[0];
        const format=measure && new Map([[1,'0'],[2,'0.00'],[3,'#,##0'],[4,'#,##0.00'],[9,'0%'],[10,'0.00%']]).get(measure.numberFormatId);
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
    applyConditionalFormattingToCells(rows, conditionalFormattingRules);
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
        kind: options.kind,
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
                defaultColumnWidth: options.worksheetModel.layout.defaultColumnWidth,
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
        drawings: (options.drawings ?? []).filter(drawing => !drawing.hidden).map((drawing) => ({
            id: drawing.id, kind: drawing.kind, name: drawing.name, anchor: drawing.anchor,
            anchorSource: drawing.anchorSource,
            ...(drawing.rotation===undefined ? {} : {rotation:drawing.rotation}),
            ...(drawing.alt ? { alt: drawing.alt } : {}),
            ...(drawing.title ? { title: drawing.title } : {}),
            ...(drawing.tree ? { tree: drawing.tree } : {}),
            ...(drawing.lockedCanvas ? { lockedCanvas:true } : {}),
            ...(drawing.control ? { control:{...drawing.control,label:drawing.control.name || drawing.tree?.text || drawing.name} } : {}),
            ...(drawing.crop ? { crop: drawing.crop } : {}),
            ...(drawing.attachmentPartPath ? { attachment: { name:drawing.name,kind:'embedded-package' } } : {}),
            ...(drawing.camera ? { camera:drawing.camera } : {}),
            ...(drawing.mimeType ? { mimeType: drawing.mimeType } : {}),
            ...(drawing.resourceDiagnostic ? { resourceDiagnostic: drawing.resourceDiagnostic }
                : drawing.resourcePartPath ? { resourceId: options.addResource(drawing.resourcePartPath) } : {}),
            ...(drawing.target ? { target: drawing.target } : {}),
            ...(drawing.chart ? { chart: drawing.chart } : {}),
            ...(drawing.slicerName ? { slicerName: drawing.slicerName } : {}),
            ...(drawing.timelineName ? { timelineName:drawing.timelineName } : {}),
        })),
        review: {
            ...(options.strict ? {layoutReadOnly:true} : {}),
            classicComments: comments,
            conversations: (options.worksheetModel?.reviewConversations ?? []).map((conversation) => ({
                id: conversation.id, reference: conversation.reference, done: conversation.done,
                ...(threadLayouts.has(conversation.messages[0].id.toUpperCase())
                    ? {noteLayout: threadLayouts.get(conversation.messages[0].id.toUpperCase())} : {}),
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

function readSpreadsheetPaperImages(pkg, worksheet, worksheetDocument, addResource, namespace) {
    const relations = parseRelationships(pkg, worksheet);
    const images = [];
    const positions = { L: 'left', C: 'center', R: 'right' };
    const section = { H: 'header', F: 'footer' };
    const variants = { O: 'odd', E: 'even', F: 'first' };
    function append(slot, identity, partPath, originalRelations, link, width, height, consumesPictureToken) {
        const relation = originalRelations.get(link);
        if (!relation || relation.targetMode === 'External' || relation.type !== namespace+'/image' || !pkg.hasPart(relation.target)) return;
        const match = /^([LCR])([HF])([OEF])?$/u.exec(slot.toUpperCase());
        if (!match) return;
        const resourceId=addResource(relation.target);
        if (!resourceId) return;
        images.push({ position: positions[match[1]], section: section[match[2]], variant: variants[match[3]] ?? 'odd',
            identity, partPath, imagePartPath: relation.target, resourceId, width, height, consumesPictureToken });
    }
    for (const [element, legacy] of [['drawingHF', false], ['legacyDrawingHF', true]]) {
        const reference = findDescendant(worksheetDocument, element);
        const relation = relations.get(getRelationshipId(reference));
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
                const dimension = key => {
                    const size = new RegExp(`(?:^|;)\\s*${key}:([\\d.]+)(pt|px|in|cm|mm)`, 'iu').exec(style);
                    return size ? Number(size[1]) * ({ pt:4/3,px:1,in:96,cm:96/2.54,mm:96/25.4 })[size[2].toLowerCase()] : undefined;
                };
                append(id, id, relation.target, imageRelationships, link, dimension('width'), dimension('height'), true);
            }
        } else {
            const byId = new Map(eligible.map(pic => [getAttribute(findDescendant(pic, 'cNvPr'), 'id'), pic]));
            for (const side of ['l','c','r']) for (const band of ['h','f']) for (const variant of ['o','e','f']) {
                const slot = side + band + variant;
                const id = getAttribute(reference, slot);
                const pic = byId.get(id);
                if (!pic) continue;
                const blip = findDescendant(pic, 'blip');
                const ext = findDescendant(findDescendant(pic, 'xfrm'), 'ext');
                const size = key => Number(getAttribute(ext, key)) / 9_525 || undefined;
                append(slot, id, relation.target, imageRelationships, getAttribute(blip, 'embed'), size('cx'), size('cy'), false);
            }
        }
    }
    return images;
}

function drawingDescendants(root) {
    const output = [];
    for (const child of getChildren(root)) output.push(child, ...drawingDescendants(child));
    return output;
}

// Project a bounded sample through the same table-style cascade as the grid.
export function tableStyleSample(table, name, rows, resources) {
    const range = parseSpreadsheetRange(table.range);
    const {styles,theme} = resources;
    const styleRegions = resolveXlsxTableStyle(styles,theme,name,false);
    if (!range || !styleRegions) return {rows:[]};
    const {startRow,startColumn,endRow,endColumn} = range;
    const sample = [];
    for (let index=startRow; index<=Math.min(startRow+4,endRow); index++) {
        const source = rows.get(index)?.cells ?? [];
        const cells = [];
        for (let column=startColumn; column<=Math.min(startColumn+3,endColumn); column++) {
            const cell=source.find(c=>c.column===column);
            cells.push({column,styleId:cell?.styleId,value:String(cell?.value??'').slice(0,60),
                style:previewCellStyle(resolveXlsxStyle(styles,theme,Number(cell?.styleId??0)),undefined)});
        }
        sample.push({index,cells});
    }
    applyStructuredTableStyles(sample,[{...table,styleRegions}],[],styles);
    return {rows:sample};
}

function applyStructuredTableStyles(rows, tables, pivots, styles) {
    const areas = [...tables.map(table => ({ ...table, pivot: false })), ...pivots.filter(pivot => pivot.location).map(pivot => ({
        ...pivot, pivot: true, range: pivot.location.reference, headerRowCount: pivot.location.firstDataRow,
        totalsRowCount: Number(pivot.rowGrandTotals), totalsRowShown: pivot.rowGrandTotals,
    }))].filter(area => area.styleRegions);
    if (!areas.length) return;
    const normal = resolveXlsxCellFormat(styles, 0);
    for (const area of areas) {
        const range = parseSpreadsheetRange(area.range);
        if (!range) continue;
        const { startRow, endRow, startColumn, endColumn } = range;
        const bodyStarts = startRow + area.headerRowCount;
        const bodyEnds = endRow - (area.totalsRowShown ? area.totalsRowCount : 0);
        const flags = area.style;
        const regions = Object.fromEntries(Object.entries(area.styleRegions.regions).map(([type, region]) => [type, {
            size: region.size, paint: previewDifferentialStyle(region.format),
        }]));
        const pickBand = (axis, offset) => {
            const first = regions['first' + axis + 'Stripe'];
            const second = regions['second' + axis + 'Stripe'];
            const firstSize = first?.size ?? 1;
            const secondSize = second?.size ?? 1;
            return offset % (firstSize + secondSize) < firstSize ? first?.paint : second?.paint;
        };
        for (const row of rows) {
            if (row.index < startRow || row.index > endRow) continue;
            for (const cell of row.cells) {
                if (cell.column < startColumn || cell.column > endColumn) continue;
                const header = row.index < bodyStarts;
                const total = row.index > bodyEnds;
                const first = cell.column === startColumn;
                const last = cell.column === endColumn;
                const overlay = {
                    ...regions.wholeTable?.paint,
                    ...(flags.showColumnStripes && !header && !total ? pickBand('Column', cell.column - startColumn) : {}),
                    ...(flags.showRowStripes && !header && !total ? pickBand('Row', row.index - bodyStarts) : {}),
                    ...(first && (flags.showFirstColumn || flags.showRowHeaders) ? regions.firstColumn?.paint : {}),
                    ...(last && flags.showLastColumn ? regions.lastColumn?.paint : {}),
                    ...(header && (!area.pivot || flags.showColumnHeaders) ? regions.headerRow?.paint : {}),
                    ...(total ? regions.totalRow?.paint : {}),
                    ...(header && first ? regions.firstHeaderCell?.paint : {}),
                    ...(header && last ? regions.lastHeaderCell?.paint : {}),
                    ...(total && first ? regions.firstTotalCell?.paint : {}),
                    ...(total && last ? regions.lastTotalCell?.paint : {}),
                };
                const direct = resolveXlsxCellFormat(styles, Number(cell.styleId ?? 0));
                if (direct.fontId !== normal.fontId) {
                    for (const name of ['fontFamily','fontSize','fontWeight','fontStyle','color','conditionalUnderline','conditionalStrike']) delete overlay[name];
                }
                if (direct.fillId !== normal.fillId) { delete overlay.backgroundColor; delete overlay.backgroundImage; }
                if (direct.borderId !== normal.borderId) {
                    for (const edge of ['borderTop','borderRight','borderBottom','borderLeft']) delete overlay[edge];
                }
                if (direct.alignment) { delete overlay.textAlign; delete overlay.verticalAlign; }
                cell.style = { ...cell.style, ...overlay };
            }
        }
    }
}
function parseXlsxSemanticPart(pkg, partPath, readXmlPart) {
    if (!pkg.hasPart(partPath)) return null;
    const document = readXmlPart?.(partPath) ?? parseOoxmlXml(pkg.readText(partPath), partPath);
    return projectOoxmlXmlDocument(processMarkupCompatibility(document, SUPPORTED_XLSX_NAMESPACES));
}
function parseSpreadsheetCell(cellNode, options, fallbackRow, semanticCell, cellPresentation, showDataTypeIcons) {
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
    const localImage = richValue?.localImage ?? (cached && {...cached,alt:richValue.webImage.alt}) ?? semanticCell?.wpsImage?.picture;
    const imageResource = localImage ? options.addResource(localImage.partPath) : undefined;
    if (richValue)
        value = richValue.displayText ?? fallbackText(richValue) ?? value;
    const formulaBarValue = formula ? `=${formula}` : value;
    const formulaDiagnostic = formula && !semanticCell?.wpsImage?.picture ? diagnoseXlsxFormula(formula) : undefined;
    let format = cellPresentation?.numberFormatEvaluation;
    if (!richValue && ['s', 'inlineStr', 'str'].includes(type) && style) {
        format = evaluateXlsxNumberFormat(value, style.numberFormat.code);
        value = format.text;
    } else if (!richValue && cellPresentation?.displayValue !== undefined) value = cellPresentation.displayValue;
    if (semanticCell?.wpsImage?.issue==='missing-id') value='#REF!';
    return {
        ref,
        row: address.row || fallbackRow,
        column: address.column,
        value,
        ...previewTextDetails(semanticCell, options.sharedStrings, options.worksheetModel?.phoneticProperties, options.textResources),
        ...(cellPresentation?.temporal ? { temporal:cellPresentation.temporal } : {}),
        ...(style?.cellControl ? {cellControl:{...style.cellControl,checked:model?.kind==='boolean'?model.value:null}} : {}),
        ...(cellPresentation?.styleDiagnostic ? { styleDiagnostic:cellPresentation.styleDiagnostic } : {}),
        occupied: !!(semanticCell?.formula || formulaNode || model && model.kind !== 'blank' || getChild(cellNode, 'v') || getChild(cellNode, 'is')),
        ...(rawValue ? { rawValue } : {}),
        ...(formula ? { formula } : {}),
        ...(formulaDiagnostic && !formulaDiagnostic.valid ? { formulaDiagnostic } : {}),
        ...(formulaBarValue ? { formulaBarValue } : {}),
        ...(imageResource ? { cellImage:{ resourceId:imageResource, alt:localImage.alt ?? '',
            partPath:localImage.partPath, relationshipId:localImage.relationshipId,
            ...(semanticCell?.wpsImage?.picture && {wpsMode:semanticCell.wpsImage.mode}) } }
            : richValue ? { dataType: previewDataType(richValue, showDataTypeIcons) } : {}),
        ...(cellPresentation?.resolvedStyle ? {
            style: previewCellStyle(cellPresentation.resolvedStyle, format),
        } : {}),
        ...(cellPresentation?.effectiveStyleIndex !== undefined ? { styleId: String(cellPresentation.effectiveStyleIndex) }
            : getAttribute(cellNode, 's') ? { styleId: getAttribute(cellNode, 's') } : {}),
    };
}
export function xlsxTextResources(entries) {
    return { styles: parseXlsxStylesModel(entries) ?? defaultXlsxStylesModel(), theme: parseXlsxThemeModel(entries) };
}
