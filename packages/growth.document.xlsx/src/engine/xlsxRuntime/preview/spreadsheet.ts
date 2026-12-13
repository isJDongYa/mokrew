// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/preview/spreadsheet.mjs
import { officePackageFromArchive, readArchiveText } from '@mokrew/document/opc/opc/package';
import { inspectXlsxPackage } from '../spreadsheet/package.js';
import { parseXlsxSharedStringTable } from '../spreadsheet/sharedStrings.js';
import { parseXlsxWorkbookModel } from '../spreadsheet/workbookModel.js';
import { parseXlsxWorksheetModel, } from '../spreadsheet/worksheetModel.js';
import { xlsxThreadPlaceholderId } from '../spreadsheet/comments.js';
import { defaultXlsxStylesModel, parseXlsxStyleColor, parseXlsxStylesModel, resolveDifferentialFont, resolveFont,
    resolveXlsxCellFormat, resolveXlsxStyleColor, resolveXlsxTableStyle } from '../spreadsheet/styles.js';
import { parseXlsxThemeModel } from '../spreadsheet/theme.js';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { XLSX_FORMULA_FUNCTION_CATALOG, diagnoseXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { evaluateXlsxConditionalFormatting } from '../spreadsheet/dataSemantics.js';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { firstOoxmlElement, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxWorksheetDrawings } from '../spreadsheet/spreadsheetDrawing.js';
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
        const drawings = workbookSheet?.kind === 'chartSheet' && source ? parseXlsxWorksheetDrawings(entries, source, {
            stableSheetId: workbookSheet.id, worksheetPart: workbookSheet.partPath,
            spreadsheetNamespace: namespace, relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
        }) : worksheetModel?.drawings;
        const paths = new Set();
        const projected = parseWorksheet(pkg, relationship.target, {
                id: workbookSheet?.id ?? relationshipId,
                sheetId: workbookSheet?.sheetId ?? parsePositiveInteger(getAttribute(sheetNode, 'sheetId')),
                name: getAttribute(sheetNode, 'name') ?? relationship.target,
                position: workbookSheet?.position ?? position,
                state: workbookSheet?.state ?? getAttribute(sheetNode, 'state') ?? 'visible',
                sharedStrings,
                textResources,
                worksheetModel,
                drawings,
                kind: workbookSheet?.kind,
                tabColor,
                addResource(path) { paths.add(path); return addResource(path); },
                readXmlPart: parsed.readXmlPart,
                advancedData: workbookModel.advancedData,
            });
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
    const paperImages = readSpreadsheetPaperImages(pkg, worksheetPartPath, worksheetDocument, options.addResource);
    const backgroundReference = getRelationshipId(findDescendant(worksheetDocument, 'picture'));
    const background = parseRelationships(pkg,worksheetPartPath).get(backgroundReference);
    const backgroundResourceId = background?.type.endsWith('/image') && background.targetMode !== 'External'
        && pkg.hasPart(background.target) ? options.addResource(background.target) : undefined;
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
    const comments = (options.worksheetModel?.comments ?? [])
        .filter(comment => !threadIds.has(xlsxThreadPlaceholderId(comment.author.name))).map((comment) => ({
        id: comment.id,
        ref: comment.reference,
        author: comment.author.name,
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
        autoFilter: table.autoFilter, filter: table.filter, columns: table.columns.map(column => ({ ...column })),
        ...(table.style ? { style: { ...table.style }, styleRegions: resolveXlsxTableStyle(options.textResources.styles,
            options.textResources.theme, table.style.name, false) } : {}),
    }));
    const pivotTables = (options.advancedData?.pivotTables ?? []).filter(({ sourcePart }) => sourcePart === worksheetPartPath)
        .map(pivot => ({ ...pivot, ...(pivot.style ? { styleRegions: resolveXlsxTableStyle(options.textResources.styles,
            options.textResources.theme, pivot.style.name, true) } : {}) }));
    applyStructuredTableStyles(rows, tables, pivotTables, options.textResources.styles);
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
            ...(drawing.control ? { control:{...drawing.control,label:drawing.tree?.text || drawing.name} } : {}),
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
            classicComments: comments,
            conversations: (options.worksheetModel?.reviewConversations ?? []).map((conversation) => ({
                id: conversation.id, reference: conversation.reference, done: conversation.done,
                messages: conversation.messages.map((message) => ({
                    id: message.id, text: message.text, done: message.done,
                    ...(message.parentId ? { parentId: message.parentId } : {}),
                    ...(message.createdAt ? { createdAt: message.createdAt } : {}),
                    author: { ...message.author },
                })),
            })),
            ...(options.worksheetModel?.protection ? { protection: options.worksheetModel.protection } : {}),
            protectedRanges: options.worksheetModel?.protectedRanges ?? [],
        },
        pivotTables,
        queryTables: (options.advancedData?.queryTables ?? []).filter(({ sourcePart }) => sourcePart === worksheetPartPath),
    };
}

function readSpreadsheetPaperImages(pkg, worksheet, worksheetDocument, addResource) {
    const relations = parseRelationships(pkg, worksheet);
    const images = [];
    const positions = { L: 'left', C: 'center', R: 'right' };
    const section = { H: 'header', F: 'footer' };
    const variants = { O: 'odd', E: 'even', F: 'first' };
    function append(slot, identity, partPath, originalRelations, link, width, height, consumesPictureToken) {
        const relation = originalRelations.get(link);
        if (!relation || relation.targetMode === 'External' || !relation.type.endsWith('/image') || !pkg.hasPart(relation.target)) return;
        const match = /^([LCR])([HF])([OEF])?$/u.exec(slot.toUpperCase());
        if (!match) return;
        images.push({ position: positions[match[1]], section: section[match[2]], variant: variants[match[3]] ?? 'odd',
            identity, partPath, imagePartPath: relation.target, resourceId: addResource(relation.target), width, height, consumesPictureToken });
    }
    for (const [element, legacy] of [['drawingHF', false], ['legacyDrawingHF', true]]) {
        const reference = findDescendant(worksheetDocument, element);
        const relation = relations.get(getRelationshipId(reference));
        if (!relation || relation.targetMode === 'External' || !relation.type.endsWith(legacy ? '/vmlDrawing' : '/drawing')) continue;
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
function previewConditionalVisual(visual) {
    return {
        ...visual,
        thresholds: visual.thresholds.map((threshold) => ({ ...threshold })),
        ...(visual.colors ? { colors: visual.colors.map((color) => ({ ...color })) } : {}),
        ...(visual.color ? { color: { ...visual.color } } : {}),
    };
}
export function applyConditionalFormattingToCells(rows, rules, formula, valueList) {
    if (!rules.length) return;
    const cells = rows.flatMap(({ cells: rowCells }) => rowCells);
    const stopped = new Set();
    const presentations = new Map();
    for (const rule of rules) {
        const ranges = rule.ranges.map(parseSpreadsheetRange).filter(Boolean);
        const covered = cells.filter(cell => ranges.some(range => cell.row >= range.startRow && cell.row <= range.endRow
            && cell.column >= range.startColumn && cell.column <= range.endColumn));
        const values = valueList && (rule.visual || ['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type))
            ? valueList(rule) : covered.map(conditionalCellValue);
        for (const cell of covered) {
            const value = conditionalCellValue(cell);
            const evaluateFormula = formula ? expression => formula(rule, cell, expression) : undefined;
            const visual = rule.visual ? conditionalVisualPresentation(rule.visual, value, values, evaluateFormula) : undefined;
            const matches = visual !== undefined || evaluateXlsxConditionalFormatting(rule, value, { values, evaluateFormula });
            if (!matches) continue;
            const presentation = presentations.get(cell.ref) ?? { ruleIds: [], matchedRuleIds: [], style: {}, visuals: [] };
            presentation.matchedRuleIds.push(rule.id);
            presentations.set(cell.ref, presentation);
            if (stopped.has(cell.ref)) continue;
            presentation.ruleIds.push(rule.id);
            const incoming = rule.differentialStyle ? previewDifferentialStyle(rule.differentialStyle) : {};
            if (visual?.kind === 'colorScale') incoming.backgroundColor = visual.color;
            for (const [property, value] of Object.entries(incoming)) {
                if (!Object.hasOwn(presentation.style, property)) presentation.style[property] = value;
            }
            if (visual && !presentation.visuals.some(item => item.kind === visual.kind)) presentation.visuals.push(visual);
            if (rule.stopIfTrue) stopped.add(cell.ref);
        }
    }
    for (const cell of cells) {
        const presentation = presentations.get(cell.ref);
        if (!presentation) continue;
        cell.conditionalFormatting = {
            ruleIds: presentation.ruleIds,
            matchedRuleIds: presentation.matchedRuleIds,
            ...(Object.keys(presentation.style).length ? { style: presentation.style } : {}),
            ...(presentation.visuals.length ? { visuals: presentation.visuals } : {}),
        };
    }
}
function conditionalCellValue(cell) {
    const value = cell.rawValue ?? cell.value;
    if (typeof value === 'number') return value;
    if ((cell.textKind === 'number' || cell.textKind === 'date') && typeof value === 'string' && value.trim() && Number.isFinite(Number(value))) {
        return Number(value);
    }
    return value;
}
function conditionalVisualPresentation(visual, value, values, evaluateFormula) {
    const numbers = values.filter(value => typeof value === 'number' && Number.isFinite(value));
    const candidate = value;
    if (!Number.isFinite(candidate) || numbers.length === 0)
        return undefined;
    const sorted = [...numbers].sort((left, right) => left - right);
    const minimum = sorted[0];
    const maximum = sorted.at(-1);
    if (visual.kind === 'colorScale') {
        const thresholds = visual.thresholds.map((threshold) => conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula));
        const colors = visual.colors.map(conditionalColor);
        if (thresholds.some((threshold) => threshold === undefined) || colors.some((color) => !color))
            return undefined;
        const color = interpolatedConditionalColor(candidate, thresholds, colors);
        return color ? { kind: 'colorScale', color } : undefined;
    }
    if (visual.kind === 'dataBar') {
        const low = conditionalThreshold(visual.thresholds[0], sorted, minimum, maximum, evaluateFormula);
        const high = conditionalThreshold(visual.thresholds[1], sorted, minimum, maximum, evaluateFormula);
        if (low === undefined || high === undefined)
            return undefined;
        const ratio = high === low ? 1 : clamp((candidate - low) / (high - low), 0, 1);
        const minLength = visual.minLength ?? 10;
        const maxLength = visual.maxLength ?? 90;
        return {
            kind: 'dataBar', percentage: round(minLength + ratio * (maxLength - minLength)),
            color: conditionalColor(visual.color) ?? '#4472C4', showValue: visual.showValue !== false,
        };
    }
    const thresholds = visual.thresholds.map((threshold) => conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula));
    if (thresholds.some((threshold) => threshold === undefined))
        return undefined;
    let iconIndex = 0;
    for (let index = 0; index < thresholds.length; index += 1) {
        const inclusive = visual.thresholds[index].greaterThanOrEqual !== false;
        if (inclusive ? candidate >= thresholds[index] : candidate > thresholds[index])
            iconIndex = index;
    }
    if (visual.reverse)
        iconIndex = thresholds.length - iconIndex - 1;
    return {
        kind: 'iconSet', iconSet: visual.iconSet, iconIndex, iconCount: thresholds.length,
        showValue: visual.showValue !== false,
    };
}
function conditionalThreshold(threshold, sorted, minimum, maximum, evaluateFormula) {
    if (threshold.type === 'min')
        return minimum;
    if (threshold.type === 'max')
        return maximum;
    const value = threshold.type === 'formula' ? Number(evaluateFormula?.(threshold.value) ?? threshold.value) : Number(threshold.value);
    if (!Number.isFinite(value))
        return undefined;
    if (threshold.type === 'num' || threshold.type === 'formula')
        return value;
    if (threshold.type === 'percent')
        return minimum + (maximum - minimum) * value / 100;
    if (threshold.type === 'percentile') {
        const rank = clamp(value, 0, 100) / 100 * Math.max(0, sorted.length - 1);
        const lower = Math.floor(rank);
        const upper = Math.ceil(rank);
        return sorted[lower] + (sorted[upper] - sorted[lower]) * (rank - lower);
    }
    return undefined;
}
function conditionalColor(color) {
    if (color?.rgb && /^[0-9A-F]{8}$/iu.test(color.rgb))
        return cssColor(color.rgb.toUpperCase());
    return undefined;
}
function interpolatedConditionalColor(value, thresholds, colors) {
    if (value <= thresholds[0])
        return colors[0];
    if (value >= thresholds.at(-1))
        return colors.at(-1);
    for (let index = 1; index < thresholds.length; index += 1) {
        if (value <= thresholds[index]) {
            const span = thresholds[index] - thresholds[index - 1];
            const ratio = span === 0 ? 1 : (value - thresholds[index - 1]) / span;
            return mixCssColors(colors[index - 1], colors[index], ratio);
        }
    }
    return colors.at(-1);
}
function mixCssColors(left, right, ratio) {
    const first = cssColorComponents(left);
    const second = cssColorComponents(right);
    if (!first || !second)
        return ratio < 0.5 ? left : right;
    const alpha = first[3] + (second[3] - first[3]) * ratio;
    const channels = [0, 1, 2].map((index) => Math.round(first[index] + (second[index] - first[index]) * ratio));
    if (Math.abs(alpha - 1) < 0.0005)
        return `#${channels.map((channel) => channel.toString(16).padStart(2, '0')).join('').toUpperCase()}`;
    return `rgba(${channels.join(', ')}, ${round(alpha, 3)})`;
}
function cssColorComponents(value) {
    const hex = /^#([0-9A-F]{6})$/iu.exec(value);
    if (hex)
        return [0, 2, 4].map((offset) => Number.parseInt(hex[1].slice(offset, offset + 2), 16)).concat(1);
    const rgba = /^rgba\((\d+), (\d+), (\d+), ([\d.]+)\)$/u.exec(value);
    return rgba ? [Number(rgba[1]), Number(rgba[2]), Number(rgba[3]), Number(rgba[4])] : undefined;
}
function previewDifferentialStyle(style) {
    const output = {};
    if (style.font) {
        if (style.font.name !== undefined)
            output.fontFamily = style.font.name;
        if (style.font.size !== undefined)
            output.fontSize = style.font.size;
        if (style.font.bold !== undefined)
            output.fontWeight = style.font.bold ? 700 : 400;
        if (style.font.italic !== undefined)
            output.fontStyle = style.font.italic ? 'italic' : 'normal';
        if (style.font.color?.rgb)
            output.color = cssColor(style.font.color.rgb);
        if (style.font.underline !== undefined) {
            output.conditionalUnderline = style.font.underline;
            output.doubleUnderline = style.font.underline.startsWith('double');
        }
        if (style.font.strike !== undefined) output.conditionalStrike = style.font.strike;
    }
    const fill = style.fill?.foreground ?? style.fill?.background;
    if (style.fill?.kind === 'pattern') {
        if (['solid', 'none'].includes(style.fill.pattern) && fill?.rgb) {
            output.backgroundColor = cssColor(fill.rgb);
            output.backgroundImage = 'none';
        } else Object.assign(output, previewPattern(style.fill));
    }
    if (style.fill?.kind === 'gradient' && style.fill.stops.length) output.backgroundImage = previewGradient(style.fill);
    if (style.alignment?.horizontal)
        output.textAlign = alignmentToCss(style.alignment.horizontal);
    if (style.alignment?.vertical)
        output.verticalAlign = style.alignment.vertical === 'center' ? 'middle' : style.alignment.vertical;
    if (style.border?.left?.style)
        output.borderLeft = previewBorder(style.border.left);
    if (style.border?.right?.style)
        output.borderRight = previewBorder(style.border.right);
    if (style.border?.top?.style)
        output.borderTop = previewBorder(style.border.top);
    if (style.border?.bottom?.style)
        output.borderBottom = previewBorder(style.border.bottom);
    return output;
}
function clamp(value, minimum, maximum) {
    return Math.min(maximum, Math.max(minimum, value));
}
function round(value, digits = 2) {
    const factor = 10 ** digits;
    return Math.round(value * factor) / factor;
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
    const formula = textContent(formulaNode).trim();
    const style = cellPresentation?.resolvedStyle;
    const model = semanticCell?.content;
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
    const localImage = richValue?.localImage;
    const imageResource = localImage ? options.addResource(localImage.partPath) : undefined;
    if (richValue)
        value = richValue.displayText ?? fallbackText(richValue) ?? value;
    const formulaBarValue = formula ? `=${formula}` : value;
    const formulaDiagnostic = formula ? diagnoseXlsxFormula(formula) : undefined;
    let format = cellPresentation?.numberFormatEvaluation;
    if (!richValue && ['s', 'inlineStr', 'str'].includes(type) && style) {
        format = evaluateXlsxNumberFormat(value, style.numberFormat.code);
        value = format.text;
    } else if (!richValue && cellPresentation?.displayValue !== undefined) value = cellPresentation.displayValue;
    return {
        ref,
        row: address.row || fallbackRow,
        column: address.column,
        value,
        ...previewTextDetails(semanticCell, options.sharedStrings, options.worksheetModel?.phoneticProperties, options.textResources),
        ...(cellPresentation?.temporal ? { temporal:cellPresentation.temporal } : {}),
        ...(cellPresentation?.styleDiagnostic ? { styleDiagnostic:cellPresentation.styleDiagnostic } : {}),
        occupied: !!(semanticCell?.formula || formulaNode || model && model.kind !== 'blank' || getChild(cellNode, 'v') || getChild(cellNode, 'is')),
        ...(rawValue ? { rawValue } : {}),
        ...(formula ? { formula } : {}),
        ...(formulaDiagnostic && !formulaDiagnostic.valid ? { formulaDiagnostic } : {}),
        ...(formulaBarValue ? { formulaBarValue } : {}),
        ...(imageResource ? { cellImage:{ resourceId:imageResource, alt:localImage.alt ?? '',
            partPath:localImage.partPath, relationshipId:localImage.relationshipId } }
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

export function previewTextDetails(cell, sharedStrings, phoneticProperties, { styles, theme } = { styles: defaultXlsxStylesModel() }) {
    const content = cell?.content;
    if (!content || content.kind === 'blank') return { occupied: !!cell?.formula };
    const isText = ['inlineString', 'sharedString', 'formulaString'].includes(content.kind);
    const rich = content.kind === 'inlineString' ? content.value
        : content.kind === 'sharedString' ? sharedStrings[content.index] : undefined;
    const result = { occupied: true, textKind: isText ? 'text' : content.kind };
    if (!rich) return result;
    const phonetic = rich.phoneticProperties ?? phoneticProperties;
    const font = phonetic && styles.fonts[phonetic.fontId];
    const readingStyle = font ? previewTextFont(resolveFont(font, theme, styles.colors)) : { fontSize: 6 };
    const pronunciations = cell.phonetic ? rich.phoneticRuns?.map(({ start, end, text }) => ({
        start, end, text, style: readingStyle, alignment: phonetic?.alignment, type: phonetic?.type,
    })) : undefined;
    if (rich.kind === 'rich' || pronunciations?.length) {
        const runs = rich.kind === 'rich' ? rich.runs.map(({ text, properties }) => ({
            text, ...(properties ? { style: previewTextFont(resolveDifferentialFont({
                ...properties, name: properties.font, size: properties.fontSize,
                color: properties.color?.kind === 'rgb' ? { ...properties.color, rgb: properties.color.argb } : properties.color,
            }, theme, styles.colors)) } : {}),
        })) : [{ text: rich.text }];
        result.richText = { runs, ...(pronunciations?.length ? { pronunciations } : {}) };
    }
    return result;
}

function previewTextFont(font) {
    return {
        ...(font.name ? { fontFamily: font.name } : {}),
        ...(font.size ? { fontSize: font.size } : {}),
        ...(font.bold !== undefined ? { fontWeight: font.bold ? 700 : 400 } : {}),
        ...(font.italic !== undefined ? { fontStyle: font.italic ? 'italic' : 'normal' } : {}),
        ...(font.color?.rgb ? { color: cssColor(font.color.rgb) } : {}),
        ...(font.underline !== undefined || font.strike !== undefined ? {
            textDecoration: [font.underline && font.underline !== 'none' ? 'underline' : '', font.strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none',
        } : {}),
        ...(font.underline?.startsWith('double') ? { doubleUnderline: true } : {}),
        ...(font.verticalAlignment ? { verticalAlign: font.verticalAlignment } : {}),
    };
}

export function previewCellStyle(style, numberFormatEvaluation) {
    const fill = style.fill.kind === 'pattern' && style.fill.pattern === 'solid'
        ? style.fill.foreground?.rgb : undefined;
    const gradient = style.fill.kind === 'gradient' && style.fill.stops.length > 0
        ? previewGradient(style.fill) : undefined;
    const pattern = style.fill.kind === 'pattern' ? previewPattern(style.fill) : undefined;
    const rightToLeft = style.alignment.readingOrder === 2;
    const leftEdge = style.border.left ?? (rightToLeft ? style.border.end : style.border.start);
    const rightEdge = style.border.right ?? (rightToLeft ? style.border.start : style.border.end);
    const diagonal = style.border.diagonal;
    const fontColor = numberFormatColor(numberFormatEvaluation?.color) ?? style.font.color?.rgb;
    return {
        ...previewTextFont(style.font),
        fontSize: style.font.size ?? 11,
        fontWeight: style.font.bold ? 700 : 400,
        fontStyle: style.font.italic ? 'italic' : 'normal',
        ...(fontColor ? { color: cssColor(fontColor) } : {}),
        fontColorSource: style.font.color,
        ...(fill ? { fillColorSource: style.fill.foreground } : {}),
        ...(fill ? { backgroundColor: cssColor(fill) } : pattern ?? {}),
        ...(gradient ? { backgroundImage: gradient } : {}),
        namedStyle: style.namedStyle?.name,
        locked: style.protection.locked !== false,
        formulaHidden: style.protection.hidden === true,
        fontVerticalAlign: style.font.verticalAlignment,
        ...(style.alignment.horizontal ? { textAlign: alignmentToCss(style.alignment.horizontal) } : {}),
        ...(style.alignment.vertical ? { verticalAlign: style.alignment.vertical === 'center' ? 'middle' : style.alignment.vertical } : {}),
        whiteSpace: style.alignment.wrapText ? 'pre-wrap' : 'nowrap',
        numberFormat: style.numberFormat.code,
        textRotation: style.alignment.textRotation ?? 0,
        indent: (style.alignment.indent ?? 0) + (style.alignment.relativeIndent ?? 0),
        shrinkToFit: style.alignment.shrinkToFit === true,
        readingOrder: style.alignment.readingOrder ?? 0,
        ...(leftEdge?.style ? { borderLeft: previewBorder(leftEdge) } : {}),
        ...(rightEdge?.style ? { borderRight: previewBorder(rightEdge) } : {}),
        ...(style.border.top?.style ? { borderTop: previewBorder(style.border.top) } : {}),
        ...(style.border.bottom?.style ? { borderBottom: previewBorder(style.border.bottom) } : {}),
        ...(diagonal?.style && diagonal.style !== 'none' && (style.border.diagonalUp || style.border.diagonalDown) ? {
            diagonalBorder: { up: style.border.diagonalUp, down: style.border.diagonalDown,
                color: cssColor(diagonal.color?.rgb ?? 'FF000000'), style: diagonal.style, width: borderWidth(diagonal.style) },
        } : {}),
    };
}
function previewPattern(fill) {
    if (fill.pattern === 'none' || fill.pattern === 'solid') return undefined;
    const ink = cssColor(fill.foreground?.rgb ?? 'FF000000');
    const backgroundColor = cssColor(fill.background?.rgb ?? 'FFFFFFFF');
    const stipple = {
        mediumGray: [2, 'M0 0h1v1H0zM1 1h1v1H1z'], darkGray: [2, 'M0 0h2v1H1v1H0z'],
        lightGray: [2, 'M0 0h1v1H0z'], gray125: [4, 'M0 0h1v1H0zM2 2h1v1H2z'], gray0625: [4, 'M0 0h1v1H0z'],
    }[fill.pattern];
    if (stipple) {
        const [size, path] = stipple;
        const tile = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}"><path fill="${ink}" d="${path}"/></svg>`;
        return { backgroundColor, backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(tile)}")` };
    }
    const orientation = fill.pattern.replace(/^(dark|light)/u, '');
    const angles = { Horizontal: [0], Vertical: [90], Down: [45], Up: [-45], Grid: [0, 90], Trellis: [45, -45] }[orientation];
    if (!angles) return undefined;
    const width = fill.pattern.startsWith('dark') ? 2 : 1;
    return { backgroundColor, backgroundImage: angles.map(angle =>
        `repeating-linear-gradient(${angle}deg, ${ink} 0 ${width}px, transparent ${width}px 5px)`).join(', ') };
}
function numberFormatColor(color) {
    const rgb = NUMBER_FORMAT_COLORS[color?.toLocaleLowerCase('und')];
    return rgb ? `FF${rgb}` : undefined;
}
export function previewNumberFormatColor(color) {
    const rgb = numberFormatColor(color);
    return rgb ? cssColor(rgb) : undefined;
}
function previewGradient(fill) {
    const stops = fill.stops.map(({ position, color }) => `${cssColor(color.rgb)} ${Math.round(position * 10000) / 100}%`).join(', ');
    if (fill.type === 'path')
        return `radial-gradient(ellipse at center, ${stops})`;
    const cssDegrees = ((90 - (fill.degree ?? 0)) % 360 + 360) % 360;
    return `linear-gradient(${cssDegrees}deg, ${stops})`;
}
function borderWidth(style) {
    return ['medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot'].includes(style) ? 2
        : ['thick', 'double'].includes(style) ? 3 : 1;
}
function previewBorder(border) {
    const width = border.style === 'none' ? 0 : borderWidth(border.style);
    const kind = border.style === 'dashed' || border.style.includes('Dash') ? 'dashed'
        : border.style === 'dotted' || border.style === 'hair' ? 'dotted'
            : border.style === 'double' ? 'double' : 'solid';
    return `${width}px ${kind} ${cssColor(border.color?.rgb ?? 'FF000000')}`;
}
function cssColor(argb) {
    const alpha = Number.parseInt(argb.slice(0, 2), 16);
    if (alpha === 255)
        return `#${argb.slice(-6)}`;
    const red = Number.parseInt(argb.slice(2, 4), 16);
    const green = Number.parseInt(argb.slice(4, 6), 16);
    const blue = Number.parseInt(argb.slice(6, 8), 16);
    return `rgba(${red}, ${green}, ${blue}, ${Math.round(alpha / 255 * 1000) / 1000})`;
}

const NUMBER_FORMAT_COLORS = Object.freeze({
    black: '000000', blue: '0000FF', cyan: '00FFFF', green: '008000',
    magenta: 'FF00FF', red: 'FF0000', white: 'FFFFFF', yellow: 'FFFF00',
});
function alignmentToCss(value) {
    if (value === 'centerContinuous')
        return 'center';
    if (value === 'distributed' || value === 'justify' || value === 'fill')
        return 'justify';
    return value;
}
export function previewDataType(richValue, showDataTypeIcons) {
    const cardFields = richValue.entries.flatMap((entry) => entry.visibility.showInCardView && isPreviewScalar(entry.value)
        ? [{ key: entry.key, valueType: entry.valueType, value: entry.value }]
        : []);
    return {
        type: richValue.type,
        ...(richValue.displayText !== undefined ? { displayText: richValue.displayText } : {}),
        ...(fallbackText(richValue) !== undefined ? { fallbackText: fallbackText(richValue) } : {}),
        ...(richValue.icon ? {
            icon: { kind: richValue.icon.kind, value: richValue.icon.value, visible: showDataTypeIcons },
        } : {}),
        cardFields,
        dotNotationKeys: richValue.entries.filter(({ visibility }) => visibility.showInDotNotation).map(({ key }) => key),
        autoCompleteKeys: richValue.entries.filter(({ visibility }) => visibility.showInAutoComplete).map(({ key }) => key),
    };
}
export function fallbackText(richValue) {
    const value = richValue.fallback?.value;
    if (value === undefined)
        return undefined;
    return typeof value === 'object' ? value.code : String(value);
}
function isPreviewScalar(value) {
    return typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean';
}
function parseSpreadsheetMerge(ref) {
    const range = parseSpreadsheetRange(ref);
    return range ? { ref, ...range } : null;
}
function parseSpreadsheetRange(ref) {
    const [startRef, endRef = startRef] = ref.split(':');
    const start = parseSpreadsheetCellReference(startRef ?? '');
    const end = parseSpreadsheetCellReference(endRef ?? '');
    return start && end
        ? {
            startRow: start.row,
            startColumn: start.column,
            endRow: end.row,
            endColumn: end.column,
        }
        : null;
}
function parseSpreadsheetCellReference(ref) {
    const match = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
    if (!match) {
        return null;
    }
    return {
        column: spreadsheetColumnNameToNumber(match[1] ?? ''),
        row: Number.parseInt(match[2] ?? '0', 10),
    };
}
function spreadsheetColumnNameToNumber(name) {
    let value = 0;
    for (const char of name.toUpperCase()) {
        value = value * 26 + char.charCodeAt(0) - 64;
    }
    return value;
}

export function projectWorksheetHyperlinks(semanticHyperlinks) {
    return semanticHyperlinks.flatMap((hyperlink) => {
        const range = parseSpreadsheetRange(hyperlink.reference);
        return range ? [{
                ref: hyperlink.reference,
                ...range,
                kind: hyperlink.kind,
                ...(hyperlink.target !== undefined ? { target: hyperlink.target } : {}),
                ...(hyperlink.location !== undefined ? { location: hyperlink.location } : {}),
                ...(hyperlink.tooltip !== undefined ? { tooltip: hyperlink.tooltip } : {}),
                ...(hyperlink.display !== undefined ? { display: hyperlink.display } : {}),
                activation: hyperlink.activation,
            }] : [];
    });
}
