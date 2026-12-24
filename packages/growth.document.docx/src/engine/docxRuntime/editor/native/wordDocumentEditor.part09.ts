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
import { itemAt } from '@mokrew/contracts/field-values';
import type { StableStructureKind, WordAstContext, WordPartChanges } from '../../wordTypes.js';
import type {
  OoxmlEntrySource, OoxmlQualifiedName, OoxmlXmlAttribute, OoxmlXmlDocument, OoxmlXmlElement,
  OoxmlXmlNode, OoxmlXmlParent,
} from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import { ensureIgnorableNamespace } from './wordAttributeNames.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { wordIdentityDomain } from '../../wordIdentifiers.js';
import { nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import { insertWordSetting } from './wordSettingsOrder.js';
import { wordSettingsContext, writeWordSettingsPart, openWordSettingsPart, ensureWordSettingsPart } from './wordDocumentEditor.part04.js';
import * as path from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { createOoxmlPartLookup, opcPartComparisonKey } from '@mokrew/document/opc/opc/package';
import { wordNamespaces } from './wordDocumentEditor.part01.js';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { insertBeforeDrawingChildren } from './wordDocumentEditor.part08.js';

function safePartExtension(fileName: string, fallback: string): string {
    const extension = path.posix.extname(path.posix.basename(fileName)).slice(1).toLowerCase();
    return /^[a-z0-9]{1,16}$/u.test(extension) ? extension : fallback;
}

function sanitizePartFileName(value: string, fallback: string): string {
    const name = path.posix.basename(value).replace(/[^A-Za-z0-9._-]/gu, '-').replace(/^\.+/u, '');
    return name || fallback;
}

const CHART_PLOT_LOCAL_NAMES = new Set([
    'areaChart', 'area3DChart', 'barChart', 'bar3DChart', 'bubbleChart', 'doughnutChart',
    'lineChart', 'line3DChart', 'ofPieChart', 'pieChart', 'pie3DChart', 'radarChart',
    'scatterChart', 'stockChart', 'surfaceChart', 'surface3DChart',
]);

function requireWordDrawing(context: WordAstContext, drawingId: string, requiredDescendant: 'chart' | 'relIds' | 'blip' | 'pic' | 'wsp' | 'wpc', selectedRelationship?: string): OoxmlXmlElement {
    if (!drawingId || drawingId.length > 512)
        throw new TypeError('DOCX drawingId is invalid');
    const placements = descendantElementsByLocalName(context.root, 'docPr')
        .filter((element) => getOoxmlAttribute(element, undefined, 'id') === drawingId)
        .map((element) => findParent(context.root, element))
        .filter((element) => element !== undefined)
        .filter((element) => descendantElementsByLocalName(element, requiredDescendant).some(node =>
            !selectedRelationship || node.attributes.some(a => a.name.localName==='id' && a.value===selectedRelationship &&
                ([OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes]).some(uri => uri === a.name.namespaceUri))));
    if (placements.length !== 1) {
        throw new Error(placements.length === 0
            ? `DOCX drawing was not found: ${drawingId}`
            : `DOCX drawingId is not unique: ${drawingId}`);
    }
    return itemAt(placements, 0);
}

function patchChartSeriesName(series: OoxmlXmlElement, name: string, prefix: string, namespaceUri: string): void {
    validateDrawingText(name, 'chart series name');
    const text = ensureDrawingChild(series, prefix, namespaceUri, 'tx');
    const stringReference = directDrawingChild(text, 'strRef');
    if (stringReference) {
        let cache = directDrawingChild(stringReference, 'strCache');
        if (!cache) {
            cache = chartElement(prefix, namespaceUri, 'strCache');
            insertBeforeDrawingChildren(stringReference, cache, new Set(['extLst']));
        }
        replaceChartCachePoints(cache, [name], false, prefix, namespaceUri);
        return;
    }
    let value = directDrawingChild(text, 'v');
    if (!value) {
        value = chartElement(prefix, namespaceUri, 'v');
        text.children.push(value);
    }
    setElementText(value, name);
}

function patchChartSeriesValues(series: OoxmlXmlElement, localName: 'bubbleSize' | 'cat' | 'val' | 'xVal' | 'yVal', values: readonly (number|null)[] | readonly string[], numeric: boolean, prefix: string, namespaceUri: string, preserveGaps = false): void {
    if (values.length < 1 || values.length > 1_000_000) {
        throw new TypeError(`DOCX chart ${localName} must contain between 1 and 1,000,000 values`);
    }
    if (numeric && values.some((value) => !(preserveGaps && value === null) && !Number.isFinite(value))) {
        throw new TypeError(`DOCX chart ${localName} contains a non-finite number`);
    }
    if (!numeric && values.some((value) => typeof value !== 'string' || value.length > 32_767)) {
        throw new TypeError(`DOCX chart ${localName} contains an invalid label`);
    }
    const container = ensureDrawingChild(series, prefix, namespaceUri, localName);
    let reference = childOoxmlElements(container).find(({ name }) => (name.localName === 'numRef' || name.localName === 'strRef'
        || name.localName === 'numLit' || name.localName === 'strLit'));
    if (!reference) {
        reference = chartElement(prefix, namespaceUri, numeric ? 'numLit' : 'strLit');
        container.children.push(reference);
    }
    const formula = directDrawingChild(reference, 'f');
    if (formula)
        setElementText(formula, resizeChartFormula(textContentInEngine(formula), values.length));
    const cacheName = numeric ? 'numCache' : 'strCache';
    let cache = directDrawingChild(reference, cacheName);
    if (!cache && (reference.name.localName === 'numRef' || reference.name.localName === 'strRef')) {
        cache = chartElement(prefix, namespaceUri, cacheName);
        insertBeforeDrawingChildren(reference, cache, new Set(['extLst']));
    }
    replaceChartCachePoints(cache ?? reference, values, numeric, prefix, namespaceUri);
}

function replaceChartCachePoints(cache: OoxmlXmlElement, values: readonly (number|null)[] | readonly string[], numeric: boolean, prefix: string, namespaceUri: string): void {
    // Per-point number formats belong to the original idx. Cache order is
    // not reliable when the workbook is sparse or the producer sorted points.
    const points = new Map<number,OoxmlXmlElement>();
    cache.children = cache.children.filter(node => {
        if (node.kind !== 'element' || node.name.namespaceUri !== namespaceUri) return true;
        if (node.name.localName === 'ptCount') return false;
        if (node.name.localName !== 'pt') return true;
        const idx = Number(getOoxmlAttribute(node, undefined, 'idx'));
        if (Number.isSafeInteger(idx) && idx >= 0) points.set(idx, node);
        return false;
    });
    const nodes = [chartElement(prefix, namespaceUri, 'ptCount', [unqualifiedAttribute('val', String(values.length))])];
    values.forEach((value, index) => {
        if (value === null) return;
        const point = points.get(index) ?? chartElement(prefix, namespaceUri, 'pt', [unqualifiedAttribute('idx', String(index))]);
        setElementText(ensureDrawingChild(point, prefix, namespaceUri, 'v'), String(value));
        nodes.push(point);
    });
    const at = cache.children.findIndex(node => node.kind === 'element' && node.name.localName === 'extLst');
    const index = at < 0 ? cache.children.length : at;
    cache.children = cache.children.slice(0, index).concat(nodes, cache.children.slice(index));
}

function resizeChartFormula(formula: string, length: number): string {
    return formula.replace(/(\$?[A-Z]{1,3}\$?)(\d+):(\$?[A-Z]{1,3}\$?)(\d+)$/u, (_match, startColumn: string, startRow: string, endColumn: string) => (`${startColumn}${startRow}:${endColumn}${Number(startRow) + length - 1}`));
}

function validateDrawingText(value: string, label: string): void {
    if (value.length > 32_767)
        throw new TypeError(`DOCX ${label} is too large`);
}

function directDrawingChild(parent: OoxmlXmlElement | undefined, localName: string): OoxmlXmlElement | undefined {
    return parent && childOoxmlElements(parent).find(({ name }) => name.localName === localName);
}

function ensureDrawingChild(parent: OoxmlXmlElement, prefix: string, namespaceUri: string, localName: string, before?: readonly string[]): OoxmlXmlElement {
    const existing = directDrawingChild(parent, localName);
    if (existing)
        return existing;
    const child = chartElement(prefix, namespaceUri, localName);
    if (before) insertBeforeDrawingChildren(parent, child, new Set(before));
    else parent.children.push(child);
    return child;
}

function chartElement(prefix: string, namespaceUri: string, localName: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), attributes, children);
}

function setElementText(element: OoxmlXmlElement, value: string): void {
    element.children = [textNode(value)];
}

function textNode(value: string): OoxmlXmlNode {
    return { kind: 'text', value };
}

function textContentInEngine(parent: OoxmlXmlParent): string {
    return parent.children.map((node) => node.kind === 'text' || node.kind === 'cdata'
        ? node.value
        : node.kind === 'element' ? textContentInEngine(node) : '').join('');
}

function chartLegendPositionValue(position: 'bottom' | 'left' | 'right' | 'top' | 'top-right'): 'b' | 'l' | 'r' | 't' | 'tr' {
    if (!['bottom', 'left', 'right', 'top', 'top-right'].includes(position))
        throw new TypeError('Unknown chart legend position');
    return position === 'bottom' ? 'b'
        : position === 'left' ? 'l'
            : position === 'right' ? 'r'
                : position === 'top' ? 't' : 'tr';
}

function patchDrawingPlacementAttributes(placement: OoxmlXmlElement, kind: 'inline' | 'floating'): void {
    if (kind === 'floating') {
        for (const [name, value] of Object.entries({
            distT: '0', distB: '0', distL: '0', distR: '0', simplePos: '0', relativeHeight: '0',
            behindDoc: '0', locked: '0', layoutInCell: '1', allowOverlap: '1',
        }))
            if (!name.startsWith('dist') || getOoxmlAttribute(placement, '', name) === undefined)
                setOoxmlAttribute(placement, ooxmlName('', name, ''), value);
    }
    else {
        for (const name of ['simplePos', 'relativeHeight', 'behindDoc', 'locked', 'layoutInCell', 'allowOverlap']) {
            setOoxmlAttribute(placement, ooxmlName('', name, ''), undefined);
        }
    }
}

function patchDrawingExtent(placement: OoxmlXmlElement, width: number | undefined, height: number | undefined): void {
    if (width === undefined && height === undefined)
        return;
    const extent = childOoxmlElements(placement).find(({ name }) => name.localName === 'extent');
    if (!extent)
        throw new Error('DOCX image extent is missing');
    if (width !== undefined)
        setOoxmlAttribute(extent, ooxmlName('', 'cx', ''), String(pointsToEmu(width)));
    if (height !== undefined)
        setOoxmlAttribute(extent, ooxmlName('', 'cy', ''), String(pointsToEmu(height)));
    const graphicData = descendantElementsByLocalName(placement, 'graphicData')[0];
    // Word canvases clip their local coordinates. Their extent does not
    // transform the shape extents inside the container.
    if (graphicData && childOoxmlElements(graphicData,OOXML_NAMESPACE.wordprocessingCanvas,'wpc').length) return;
    const group = graphicData && childOoxmlElements(graphicData).find(node => node.name.localName === 'wgp');
    const groupTransform = group && childOoxmlElements(group)
        .find(node => node.name.localName === 'grpSpPr');
    // Resizing a group changes its parent viewport, leaving each child's transform and the group's chExt intact.
    const transformExtents = group ? (groupTransform ? descendantElementsByLocalName(groupTransform, 'ext') : [])
        : descendantElementsByLocalName(placement, 'ext');
    for (const transformExtent of transformExtents) {
        if (getOoxmlAttribute(transformExtent, undefined, 'cx') === undefined
            && getOoxmlAttribute(transformExtent, undefined, 'cy') === undefined)
            continue;
        if (width !== undefined)
            setOoxmlAttribute(transformExtent, ooxmlName('', 'cx', ''), String(pointsToEmu(width)));
        if (height !== undefined)
            setOoxmlAttribute(transformExtent, ooxmlName('', 'cy', ''), String(pointsToEmu(height)));
    }
}

function reorderDrawingPlacementChildren(placement: OoxmlXmlElement, options: Readonly<{
    placement: 'inline' | 'floating';
    wrap?: 'none' | 'square' | 'tight' | 'through' | 'top-bottom';
    horizontalOffset?: number;
    verticalOffset?: number;
  }>): void {
    const wp = placement.name.namespaceUri;
    const wpPrefix = placement.name.prefix || 'wp';
    const direct = (name: string) => childOoxmlElements(placement)
        .find((child) => child.name.namespaceUri === wp && child.name.localName === name);
    const extent = direct('extent');
    const effectExtent = direct('effectExtent');
    const docPr = direct('docPr');
    const frameProperties = direct('cNvGraphicFramePr');
    const graphic = childOoxmlElements(placement).find(({ name }) => name.localName === 'graphic');
    if (!extent || !docPr || !graphic)
        throw new Error('DOCX image DrawingML structure is incomplete');
    if (options.placement === 'inline') {
        placement.children = [extent, ...(effectExtent ? [effectExtent] : []), docPr,
            ...(frameProperties ? [frameProperties] : []), graphic];
        return;
    }
    const currentHorizontal = drawingOffsetFromPlacement(placement, 'positionH');
    const currentVertical = drawingOffsetFromPlacement(placement, 'positionV');
    const currentWrapKind = drawingWrapFromPlacement(placement);
    const currentWrap = childOoxmlElements(placement, wp).find(({ name }) => (['wrapNone', 'wrapSquare', 'wrapTight', 'wrapThrough', 'wrapTopAndBottom'].includes(name.localName)));
    const simplePosition = ooxmlElement(ooxmlName(wpPrefix, 'simplePos', wp), [
        unqualifiedAttribute('x', '0'), unqualifiedAttribute('y', '0'),
    ]);
    const position = (name: 'positionH' | 'positionV', relativeFrom: string, points: number) => ooxmlElement(ooxmlName(wpPrefix, name, wp), [unqualifiedAttribute('relativeFrom', relativeFrom)], [
        ooxmlElement(ooxmlName(wpPrefix, 'posOffset', wp), [], [{ kind: 'text', value: String(pointsToSignedEmu(points)) }]),
    ]);
    const requestedWrap = options.wrap ?? currentWrapKind ?? 'none';
    const wrap = currentWrap && requestedWrap === currentWrapKind
        ? currentWrap
        : drawingWrapElement(requestedWrap, wpPrefix, wp);
    placement.children = [
        simplePosition,
        position('positionH', 'column', options.horizontalOffset ?? currentHorizontal ?? 0),
        position('positionV', 'paragraph', options.verticalOffset ?? currentVertical ?? 0),
        extent,
        ...(effectExtent ? [effectExtent] : []),
        wrap,
        docPr,
        ...(frameProperties ? [frameProperties] : []),
        graphic,
    ];
}

function drawingWrapElement(wrap: 'none' | 'square' | 'tight' | 'through' | 'top-bottom', prefix: string, namespaceUri: string): OoxmlXmlElement {
    const localName = wrap === 'top-bottom' ? 'wrapTopAndBottom'
        : wrap === 'none' ? 'wrapNone'
            : wrap === 'square' ? 'wrapSquare'
                : wrap === 'tight' ? 'wrapTight' : 'wrapThrough';
    if (wrap === 'tight' || wrap === 'through') {
        const point = (localName: 'start' | 'lineTo', x: number, y: number) => ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [unqualifiedAttribute('x', String(x)), unqualifiedAttribute('y', String(y))]);
        return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [unqualifiedAttribute('wrapText', 'bothSides')], [ooxmlElement(ooxmlName(prefix, 'wrapPolygon', namespaceUri), [unqualifiedAttribute('edited', '0')], [
                point('start', 0, 0),
                point('lineTo', 0, 21600),
                point('lineTo', 21600, 21600),
                point('lineTo', 21600, 0),
                point('lineTo', 0, 0),
            ])]);
    }
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), wrap === 'square' ? [unqualifiedAttribute('wrapText', 'bothSides')] : []);
}

function drawingWrapFromPlacement(placement: OoxmlXmlElement): 'none' | 'square' | 'tight' | 'through' | 'top-bottom' | undefined {
    const names = new Map<string, 'none' | 'square' | 'tight' | 'through' | 'top-bottom'>([
        ['wrapNone', 'none'], ['wrapSquare', 'square'], ['wrapTight', 'tight'],
        ['wrapThrough', 'through'], ['wrapTopAndBottom', 'top-bottom'],
    ]);
    for (const child of childOoxmlElements(placement, placement.name.namespaceUri)) {
        const value = names.get(child.name.localName);
        if (value)
            return value;
    }
    return undefined;
}

function drawingOffsetFromPlacement(placement: OoxmlXmlElement, name: 'positionH' | 'positionV'): number | undefined {
    const position = childOoxmlElements(placement, placement.name.namespaceUri, name)[0];
    const offset = position && childOoxmlElements(position, placement.name.namespaceUri, 'posOffset')[0];
    const text = offset?.children.find((node) => node.kind === 'text');
    const value = text?.kind === 'text' ? text.value : undefined;
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed / 12_700 : undefined;
}

function addImageRelationship(partChanges: WordPartChanges, sourcePartPath: string, target: string, wordNamespace: string): string {
    return ensurePartRelationship(partChanges, sourcePartPath, wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/image'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target, undefined);
}

function ensurePartRelationship(partChanges: OoxmlPartDrafts, sourcePartPath: string, type: string, target: string, targetMode?: 'Internal' | 'External'): string {
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    const document: OoxmlXmlDocument = partChanges.has(relationshipsPath)
        ? partChanges.read(relationshipsPath)
        : { kind: 'document', children: [ooxmlElement(ooxmlName('', 'Relationships', OOXML_NAMESPACE.relationships), [
            { name: ooxmlName('', 'xmlns', 'http://www.w3.org/2000/xmlns/'), value: OOXML_NAMESPACE.relationships },
        ])] };
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'Relationships');
    if (!root)
        throw new Error(`DOCX relationships root is missing: ${relationshipsPath}`);
    const existing = childOoxmlElements(root).filter((element) => element.name.localName === 'Relationship');
    const matching = existing.find((element) => getOoxmlAttribute(element, undefined, 'Type') === type
        && getOoxmlAttribute(element, undefined, 'Target') === target
        && (getOoxmlAttribute(element, undefined, 'TargetMode') ?? 'Internal') === (targetMode ?? 'Internal'));
    const matchingId = getOoxmlAttribute(matching, undefined, 'Id');
    if (matchingId)
        return matchingId;
    let suffix = 1;
    const ids = new Set(existing.map((element) => getOoxmlAttribute(element, undefined, 'Id')));
    while (ids.has(`rId${suffix}`))
        suffix += 1;
    const id = `rId${suffix}`;
    root.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'Relationship', root.name.namespaceUri), [
        unqualifiedAttribute('Id', id),
        unqualifiedAttribute('Type', type),
        unqualifiedAttribute('Target', target),
        ...(targetMode ? [unqualifiedAttribute('TargetMode', targetMode)] : []),
    ]));
    partChanges.write(relationshipsPath, document);
    return id;
}

function relationshipTargetById(partChanges: WordPartChanges, sourcePartPath: string, relationshipId: string): string | undefined {
    const relationship = partRelationshipById(partChanges, sourcePartPath, relationshipId, false);
    const target = relationship?.target;
    if (!target || relationship?.targetMode === 'External')
        return undefined;
    return target.startsWith('/')
        ? target.slice(1)
        : path.posix.normalize(path.posix.join(path.posix.dirname(sourcePartPath), target));
}

function partRelationshipById(partChanges: WordPartChanges, sourcePartPath: string, relationshipId: string, allowExternal = false): Readonly<{ type: string; target: string; targetMode?: string }> | undefined {
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    if (!partChanges.has(relationshipsPath))
        return undefined;
    const document = partChanges.inspect(relationshipsPath);
    const root = document.children.find((node): node is OoxmlXmlElement => (node.kind === 'element' && node.name.localName === 'Relationships'));
    const relationship = root && childOoxmlElements(root).find((element) => (element.name.localName === 'Relationship'
        && getOoxmlAttribute(element, undefined, 'Id') === relationshipId
        && (allowExternal || getOoxmlAttribute(element, undefined, 'TargetMode') !== 'External')));
    const target = getOoxmlAttribute(relationship, undefined, 'Target');
    const type = getOoxmlAttribute(relationship, undefined, 'Type');
    if (!target || !type)
        return undefined;
    const targetMode = getOoxmlAttribute(relationship, undefined, 'TargetMode');
    return { type, target, ...(targetMode ? { targetMode } : {}) };
}

function removePartRelationship(partChanges: WordPartChanges, sourcePartPath: string, relationshipId: string): void {
    const relationshipsPath = relationshipPartPath(sourcePartPath);
    if (!partChanges.has(relationshipsPath))
        return;
    const document = partChanges.read(relationshipsPath);
    const root = document.children.find((node): node is OoxmlXmlElement => (node.kind === 'element' && node.name.localName === 'Relationships'));
    const relationship = root && childOoxmlElements(root).find((element) => (element.name.localName === 'Relationship'
        && getOoxmlAttribute(element, undefined, 'Id') === relationshipId));
    if (!root || !relationship)
        throw new Error(`DOCX relationship does not exist: ${relationshipId}`);
    removeNode(root, relationship);
    partChanges.write(relationshipsPath, document);
}

function nextWordStoryPartPath(entries: { has(path: string): boolean; keys(): Iterable<string, void, void> }, documentPartPath: string, story: 'header' | 'footer'): string {
    const directory = path.posix.dirname(documentPartPath);
    const lookup = createOoxmlPartLookup(entries);
    let suffix = 1;
    while (lookup(path.posix.join(directory, `${story}${suffix}.xml`)))
        suffix += 1;
    return path.posix.join(directory, `${story}${suffix}.xml`);
}

function ensureWordDocumentSetting(documentPartPath: string, context: WordAstContext, localName: string): void {
    const settings = ensureWordSettingsPart(documentPartPath, context);
    if (!directWordChild(settings.root, localName)) {
        insertWordSetting(settings.root, wordElement(wordSettingsContext(context, settings.root), localName));
    }
    writeWordSettingsPart(context, settings);
}

function removeWordDocumentSetting(documentPartPath: string, context: WordAstContext, localName: string): void {
    const settings = openWordSettingsPart(documentPartPath, context);
    if (!settings)
        return;
    const setting = directWordChild(settings.root, localName);
    if (!setting)
        return;
    removeNode(settings.root, setting);
    writeWordSettingsPart(context, settings);
}

function findContentTypeOverride(root: OoxmlXmlParent, partName: string) {
    const key = opcPartComparisonKey(partName.slice(1));
    return childOoxmlElements(root, OOXML_NAMESPACE.contentTypes, 'Override').find(element => {
        const name = getOoxmlAttribute(element, undefined, 'PartName');
        return name && opcPartComparisonKey(name.slice(1)) === key;
    });
}

function ensureContentTypeOverride(partChanges: OoxmlPartDrafts, partName: string, contentType: string): void {
    const partPath = '[Content_Types].xml';
    const document = partChanges.read(partPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'Types');
    if (!root)
        throw new Error('OOXML content types root is missing');
    const existing = findContentTypeOverride(root, partName);
    if (existing) {
        if (getOoxmlAttribute(existing, undefined, 'ContentType') === contentType)
            return;
        setOoxmlAttribute(existing, ooxmlName('', 'ContentType', ''), contentType);
    }
    else {
        root.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'Override', root.name.namespaceUri), [
            unqualifiedAttribute('PartName', partName),
            unqualifiedAttribute('ContentType', contentType),
        ]));
    }
    partChanges.write(partPath, document);
}

function removeContentTypeOverride(partChanges: WordPartChanges, partName: string): void {
    const partPath = '[Content_Types].xml';
    const document = partChanges.read(partPath);
    const root = document.children.find((node): node is OoxmlXmlElement => (node.kind === 'element' && node.name.localName === 'Types'));
    if (!root)
        throw new Error('OOXML content types root is missing');
    const override = findContentTypeOverride(root, partName);
    if (!override) return;
    removeNode(root, override);
    partChanges.write(partPath, document);
}

// Drawing identities, names and geometry belong to the individual instance.
// Only share an OPC part when its bytes and effective declared media type match.
export function reusableWordPicture(entries: OoxmlEntrySource & {matchResource?(bytes:Uint8Array):(path:string)=>boolean}, directory: string, mimeType: string, bytes: Uint8Array, partChanges: WordPartChanges) {
    const matches = entries.matchResource?.(bytes) ?? ((file: string) => {
        const content = entries.get(file);
        return content?.byteLength === bytes.byteLength && Buffer.compare(content,bytes) === 0;
    });
    let types: OoxmlXmlNode | undefined;
    for (const file of entries.keys()) {
        if (path.posix.dirname(file) !== directory || !/^[a-z0-9_][a-z0-9_.-]*[.](png|gif|jpe?g|svg)$/iu.test(path.posix.basename(file))) continue;
        if (!matches(file)) continue;
        if (!types) {
            const manifest = '[Content_Types].xml';
            const document = partChanges.read(manifest);
            types = document.children.find(node => node.kind === 'element' && node.name.localName === 'Types');
            if (!types) break;
        }
        const key = opcPartComparisonKey(file);
        let declarations = childOoxmlElements(types, OOXML_NAMESPACE.contentTypes, 'Override').filter(node => {
            const name = getOoxmlAttribute(node, undefined, 'PartName');
            return name?.startsWith('/') && opcPartComparisonKey(name.slice(1)) === key;
        });
        if (!declarations.length) {
            const extension = path.posix.extname(file).slice(1).toLowerCase();
            declarations = childOoxmlElements(types, OOXML_NAMESPACE.contentTypes, 'Default')
                .filter(node => getOoxmlAttribute(node, undefined, 'Extension')?.toLowerCase() === extension);
        }
        if (declarations.length === 1 && getOoxmlAttribute(declarations[0], undefined, 'ContentType') === mimeType) return file;
    }
    return undefined;
}

function ensureImageContentType(partChanges: WordPartChanges, extension: string, mimeType: string, imagePath: string): void {
    const partPath = '[Content_Types].xml';
    const document = partChanges.read(partPath);
    const root = document.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === 'Types');
    if (!root)
        throw new Error('OOXML content types root is missing');
    const defaults = childOoxmlElements(root, OOXML_NAMESPACE.contentTypes, 'Default');
    const existing = defaults.find((element) => getOoxmlAttribute(element, undefined, 'Extension')?.toLowerCase() === extension);
    // A default belongs to every part with that extension. Never change an
    // existing resource's type just to register a single new drawing.
    const name = '/' + imagePath;
    if (findContentTypeOverride(root, name) || existing && getOoxmlAttribute(existing, undefined, 'ContentType') !== mimeType) {
        return ensureContentTypeOverride(partChanges, name, mimeType);
    }
    if (existing) return;
    root.children.push(ooxmlElement(ooxmlName(root.name.prefix, 'Default', root.name.namespaceUri), [
        unqualifiedAttribute('Extension', extension),
        unqualifiedAttribute('ContentType', mimeType),
    ]));
    partChanges.write(partPath, document);
}

function patchValChild(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix'>, parent: OoxmlXmlElement, localName: string, value: string | null | undefined): void {
    if (value === undefined)
        return;
    const child = directWordChild(parent, localName);
    if (value === null) {
        if (child)
            removeNode(parent, child);
        return;
    }
    const target = child ?? ensureWordChild(context, parent, localName);
    setOoxmlAttribute(target, wordName(context, 'val'), value);
}

function patchToggleChild(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix'>, parent: OoxmlXmlElement, localName: string, value: boolean | null | undefined): void {
    if (value === undefined)
        return;
    const child = directWordChild(parent, localName);
    if (value === null) {
        if (child)
            removeNode(parent, child);
        return;
    }
    const target = child ?? ensureWordChild(context, parent, localName);
    setOoxmlAttribute(target, wordName(context, 'val'), value ? undefined : '0');
}

function patchNumericProperty(context: WordAstContext, parent: OoxmlXmlElement, localName: string, values: Readonly<Record<string, string | null | undefined>>): void {
    if (!Object.values(values).some((value) => value !== undefined))
        return;
    const child = directWordChild(parent, localName) ?? ensureWordChild(context, parent, localName);
    for (const [name, value] of Object.entries(values)) {
        if (value !== undefined)
            setOoxmlAttribute(child, wordName(context, name), value === null ? undefined : value);
    }
    if (child.attributes.length === 0 && child.children.length === 0)
        removeNode(parent, child);
}

function ensureWordChild(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix'>, parent: OoxmlXmlElement, localName: string, index?: number): OoxmlXmlElement {
    const existing = directWordChild(parent, localName);
    if (existing)
        return existing;
    const child = wordElement(context, localName);
    // A paste can introduce spacing, alignment and pagination together.
    // Insert each missing paragraph property in CT_PPr order, preserving
    // existing properties (including revision or section tails) in place.
    if (index === undefined && isWord(parent, 'pPr')) {
        insertWordPropertyChild(context, parent, child);
        return child;
    }
    // CT_Row permits tblPrEx only before trPr. Preserve its position even
    // when whitespace or comments separate the row's property elements.
    if (localName === 'trPr' && isWord(parent, 'tr')) {
        const exception = directWordChild(parent, 'tblPrEx');
        index = exception ? parent.children.indexOf(exception) + 1 : 0;
    }
    parent.children.splice(index ?? parent.children.length, 0, child);
    return child;
}

function directWordChild(parent: OoxmlXmlParent | undefined, localName: string): OoxmlXmlElement | undefined {
    return parent?.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, localName));
}

function removeDirectWordChild(parent: OoxmlXmlElement, localName: string): void {
    const child = directWordChild(parent, localName);
    if (child)
        removeNode(parent, child);
}

function wordElement(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix'>, localName: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlNode[] = []): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(context.wordPrefix, localName, context.wordNamespace), attributes, children);
}

function wordValElement(context: Pick<WordAstContext,'wordNamespace'|'wordPrefix'>, localName: string, value: string): OoxmlXmlElement {
    return wordElement(context, localName, [wordAttribute(context, 'val', value)]);
}

function wordAttribute(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix'>, localName: string, value: string): OoxmlXmlAttribute {
    return attribute(wordName(context, localName), value);
}

function wordName(context: Pick<WordAstContext, 'wordNamespace' | 'wordPrefix'>, localName: string): OoxmlQualifiedName {
    return ooxmlName(context.wordPrefix, localName, context.wordNamespace);
}

function attribute(name: OoxmlQualifiedName, value: string): OoxmlXmlAttribute {
    return { name, value };
}

function unqualifiedAttribute(localName: string, value: string): OoxmlXmlAttribute {
    return attribute(ooxmlName('', localName, ''), value);
}

function wordRelationshipNamespace(context: WordAstContext): string {
    return context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? OOXML_NAMESPACE.strictRelationshipAttributes
        : OOXML_NAMESPACE.relationshipAttributes;
}

function ensureNamespace(element: OoxmlXmlElement, prefix: string, namespaceUri: string): void {
    const name: OoxmlQualifiedName = {
        qualifiedName: `xmlns:${prefix}`,
        prefix: 'xmlns',
        localName: prefix,
        namespaceUri: OOXML_NAMESPACE.xmlns,
    };
    setOoxmlAttribute(element, name, namespaceUri);
}

function isWord(element: OoxmlXmlNode, localName: string): boolean {
    return element.kind === 'element' && wordNamespaces.has(element.name.namespaceUri) && element.name.localName === localName;
}

function insertAfter(root: OoxmlXmlElement, target: OoxmlXmlElement, node: OoxmlXmlNode): void {
    const parent = findParent(root, target);
    if (!parent)
        throw new Error(`DOCX AST parent is missing for ${target.name.qualifiedName}`);
    const index = parent.children.indexOf(target);
    parent.children.splice(index + 1, 0, node);
}

function removeNode(root: OoxmlXmlElement, target: OoxmlXmlNode): void {
    if (root === target)
        throw new Error('Cannot remove the DOCX document root');
    const parent = findParent(root, target);
    if (!parent)
        throw new Error('DOCX AST node parent is missing');
    parent.children.splice(parent.children.indexOf(target), 1);
}

function findParent(parent: OoxmlXmlElement, target: OoxmlXmlNode): OoxmlXmlElement | undefined {
    if (parent.children.includes(target))
        return parent;
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        const nested = findParent(child, target);
        if (nested)
            return nested;
    }
    return undefined;
}

function findAncestor(root: OoxmlXmlElement, target: OoxmlXmlNode, predicate: (element: OoxmlXmlElement) => boolean): OoxmlXmlElement | undefined {
    const path: OoxmlXmlElement[] = [];
    const visit = (element: OoxmlXmlElement) => {
        for (const child of element.children) {
            if (child === target)
                return true;
            if (child.kind !== 'element')
                continue;
            path.push(child);
            if (visit(child))
                return true;
            path.pop();
        }
        return false;
    };
    if (!visit(root))
        return undefined;
    return [...path].reverse().find(predicate);
}

function visit(parent: OoxmlXmlElement, visitor: (element: OoxmlXmlElement) => void): void {
    for (const child of parent.children) {
        if (child.kind !== 'element')
            continue;
        visitor(child);
        visit(child, visitor);
    }
}

function descendantElementsByLocalName(parent: OoxmlXmlElement, localName: string): OoxmlXmlElement[] {
    const output: OoxmlXmlElement[] = [];
    visit(parent, (element) => {
        if (element.name.localName === localName)
            output.push(element);
    });
    return output;
}

function decodeImage(base64: string): Uint8Array {
    if (!base64 || base64.length > 80_000_000)
        throw new TypeError('DOCX image payload is empty or too large');
    const buffer = Buffer.from(base64, 'base64');
    if (buffer.byteLength === 0)
        throw new TypeError('DOCX image payload is invalid');
    return new Uint8Array(buffer);
}

function sanitizeImageName(value: string | undefined, extension: string): string {
    const fallback = `image-${nextDocumentIdentifierBytes(4).toString('hex')}.${extension}`;
    if (!value)
        return fallback;
    const base = path.posix.basename(value).replace(/[^A-Za-z0-9._-]/gu, '-').replace(/^\.+/u, '');
    if (!base)
        return fallback;
    return base.toLowerCase().endsWith(`.${extension}`) ? base : `${base.replace(/\.[^.]+$/u, '')}.${extension}`;
}

function uniquePartPath(entries: { has(path: string): boolean; keys(): Iterable<string, void, void> }, directory: string, fileName: string): string {
    const lookup = createOoxmlPartLookup(entries);
    let candidate = path.posix.join(directory, fileName);
    if (!lookup(candidate))
        return candidate;
    const extension = path.posix.extname(fileName);
    const base = fileName.slice(0, -extension.length);
    let suffix = 2;
    while (lookup(candidate))
        candidate = path.posix.join(directory, `${base}-${suffix++}${extension}`);
    return candidate;
}

function relationshipPartPath(sourcePartPath: string): string {
    return path.posix.join(path.posix.dirname(sourcePartPath), '_rels', `${path.posix.basename(sourcePartPath)}.rels`);
}

function assertGridSize(rows: number, columns: number): void {
    if (!Number.isInteger(rows) || !Number.isInteger(columns) || rows < 1 || columns < 1 || rows > 1_000 || columns > 63) {
        throw new TypeError('DOCX table dimensions must be 1-1000 rows and 1-63 columns');
    }
}

function randomWordId(): string {
    return nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
}

function deterministicWordIdentifier(partPath: string, kind: 'paragraph' | StableStructureKind | `merge-${string}-${number}`, index: number, length: 8 | 32, attempt: number): string {
    return sha256Hex([
        wordIdentityDomain,
        partPath,
        kind,
        String(index),
        String(attempt),
    ].join('\u0000'))
        .slice(0, length);
}

function pointUpdate(value: number | null | undefined): string | null | undefined {
    return value === null ? null : value === undefined ? undefined : String(pointsToTwips(value));
}

function pointsToTwips(value: number): number {
    if (!Number.isFinite(value) || value < 0 || value > 100_000)
        throw new TypeError('DOCX point value is outside the supported range');
    return Math.round(value * 20);
}

function pointsToEmu(value: number): number {
    return Math.round(positiveDimension(value, 1) * 12_700);
}

function pointsToSignedEmu(value: number): number {
    const emu = Math.round(value * 12_700);
    if (!Number.isFinite(value) || emu < -2147483648 || emu > 2147483647) {
        throw new TypeError('DOCX drawing position is outside the supported range');
    }
    return emu;
}

function numberValue(value: string | undefined): number | undefined {
    const parsed = value === undefined ? Number.NaN : Number(value);
    return Number.isFinite(parsed) ? parsed : undefined;
}

function normalizeColor(value: string | null | undefined): string | undefined {
    if (!value)
        return undefined;
    const normalized = value.replace(/^#/u, '').toUpperCase();
    if (!/^[0-9A-F]{6}$/u.test(normalized))
        throw new TypeError(`Invalid DOCX color: ${value}`);
    return normalized;
}

function positiveDimension(value: number | undefined, fallback: number): number {
    if (value === undefined)
        return fallback;
    if (!Number.isFinite(value) || value <= 0 || value > 10_000)
        throw new TypeError('DOCX image dimension is invalid');
    return value;
}

function escapeXml(value: string): string {
    return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
}
export { safePartExtension, sanitizePartFileName, CHART_PLOT_LOCAL_NAMES, requireWordDrawing, patchChartSeriesName, patchChartSeriesValues, replaceChartCachePoints, resizeChartFormula, validateDrawingText, directDrawingChild, ensureDrawingChild, chartElement, setElementText, textNode, textContentInEngine, chartLegendPositionValue, patchDrawingPlacementAttributes, patchDrawingExtent, reorderDrawingPlacementChildren, drawingWrapElement, drawingWrapFromPlacement, drawingOffsetFromPlacement, addImageRelationship, ensurePartRelationship, relationshipTargetById, partRelationshipById, removePartRelationship, nextWordStoryPartPath, ensureWordDocumentSetting, removeWordDocumentSetting, ensureContentTypeOverride, removeContentTypeOverride, ensureImageContentType, patchValChild, patchToggleChild, patchNumericProperty, ensureWordChild, directWordChild, removeDirectWordChild, wordElement, wordValElement, wordAttribute, wordName, attribute, unqualifiedAttribute, wordRelationshipNamespace, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter, removeNode, findParent, findAncestor, visit, descendantElementsByLocalName, decodeImage, sanitizeImageName, uniquePartPath, relationshipPartPath, assertGridSize, randomWordId, deterministicWordIdentifier, pointUpdate, pointsToTwips, pointsToEmu, pointsToSignedEmu, numberValue, normalizeColor, positiveDimension, escapeXml };
