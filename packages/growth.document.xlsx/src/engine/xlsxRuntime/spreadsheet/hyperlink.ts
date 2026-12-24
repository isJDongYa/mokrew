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
import type { XlsxHyperlinkActivation, XlsxHyperlinkParseContext, XlsxWorksheetHyperlinkModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph } from '../opc/partTrees.js';
import { dirname, resolve } from 'node:path';
import { localHyperlink } from './localHyperlink.js';
import { getOoxmlAttribute, childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import '@mokrew/document/opc/ooxml/packageModel';
import { parseXlsxCellRangeReference } from './cellReference.js';
const MAX_WORKSHEET_HYPERLINKS = 100_000;
const BLOCKED_HYPERLINK_SCHEMES = new Set([
    'javascript', 'data', 'vbscript', 'shell', 'command', 'powershell', 'ms-msdt',
]);
const DIRECT_HYPERLINK_SCHEMES = new Set(['http', 'https', 'mailto']);
export function parseXlsxWorksheetHyperlinks(entries: OoxmlArchiveEntries, container: OoxmlXmlElement | undefined, context: XlsxHyperlinkParseContext): readonly XlsxWorksheetHyperlinkModel[] {
    if (!container)
        return Object.freeze([]);
    const elements = childOoxmlElements(container);
    if (elements.length === 0)
        throw new Error('XLSX hyperlinks must contain at least one hyperlink');
    if (elements.length > MAX_WORKSHEET_HYPERLINKS) {
        throw new RangeError(`XLSX worksheet hyperlink count exceeds ${MAX_WORKSHEET_HYPERLINKS}`);
    }
    if (elements.some((element) => element.name.namespaceUri !== context.spreadsheetNamespace
        || element.name.localName !== 'hyperlink')) {
        throw new Error('XLSX hyperlinks contains an unsupported child element');
    }
    const relationships = readXlsxPackageGraph(entries).relationshipSets
        .find(({ sourcePart }) => sourcePart === context.worksheetPart)?.relationships ?? [];
    const output: XlsxWorksheetHyperlinkModel[] = [];
    for (const element of elements) {
        const rawReference = getOoxmlAttribute(element, undefined, 'ref');
        if (!rawReference)
            throw new Error('XLSX hyperlink ref is required');
        const range = parseXlsxCellRangeReference(rawReference);
        const overlap = output.find((candidate) => rangesOverlap(parseXlsxCellRangeReference(candidate.reference), range));
        if (overlap)
            throw new Error(`XLSX hyperlink ranges overlap: ${overlap.reference} and ${range.reference}`);
        const relationshipId = getOoxmlAttribute(element, context.relationshipAttributeNamespace, 'id');
        const relationship = relationshipId === undefined
            ? undefined
            : relationships.find(({ id }) => id === relationshipId);
        if (relationshipId !== undefined && !relationship) {
            throw new Error(`XLSX hyperlink relationship is missing: ${context.worksheetPart}#${relationshipId}`);
        }
        if (relationship) {
            const expectedType = `${context.documentRelationshipNamespace}/hyperlink`;
            if (relationship.type !== expectedType) {
                throw new Error(`XLSX hyperlink relationship type is invalid: ${relationship.type}`);
            }
            if (relationship.targetMode === 'Internal' && !entries.has(itemAt(relationship.resolvedTarget.split('#', 1), 0)))
                throw new Error(`XLSX internal hyperlink target is missing: ${relationshipId}`);
        }
        const location = optionalAttribute(element, 'location');
        const tooltip = optionalAttribute(element, 'tooltip');
        const display = optionalAttribute(element, 'display');
        const target = relationship?.targetMode === 'External' ? relationship.target : undefined;
        const internalPart = relationship?.targetMode === 'Internal' ? relationship.resolvedTarget : undefined;
        const policy = target === undefined
            ? { activation: 'allowed' as const }
            : classifyXlsxHyperlinkTarget(target);
        output.push(Object.freeze({
            id: `${context.stableSheetId}:hyperlink:${range.reference}`,
            reference: range.reference,
            startCell: range.startCell,
            endCell: range.endCell,
            kind: target !== undefined ? 'external' : location !== undefined || internalPart !== undefined ? 'internal' : 'none',
            ...(internalPart !== undefined ? { internalPart } : {}),
            ...(relationshipId !== undefined ? { relationshipId } : {}),
            ...(target !== undefined ? { target } : {}),
            ...(location !== undefined ? { location } : {}),
            ...(tooltip !== undefined ? { tooltip } : {}),
            ...(display !== undefined ? { display } : {}),
            ...policy,
        }));
    }
    return Object.freeze(output);
}
export function classifyXlsxHyperlinkTarget(target: string): {
  readonly activation: XlsxHyperlinkActivation;
  readonly scheme?: string;
} {
    const value = target.trim();
    const match = /^[A-Za-z][A-Za-z0-9+.-]*:/u.exec(value);
    const windowsDrive = /^[A-Za-z]:[\\/]/u.test(value);
    const scheme = windowsDrive ? undefined : match?.[0].slice(0, -1).toLowerCase();
    if (scheme && BLOCKED_HYPERLINK_SCHEMES.has(scheme)) {
        return Object.freeze({ activation: 'blocked', scheme });
    }
    if (scheme && DIRECT_HYPERLINK_SCHEMES.has(scheme)) {
        return Object.freeze({ activation: 'allowed', scheme });
    }
    return Object.freeze({
        activation: 'confirmation-required',
        ...(scheme ? { scheme } : {}),
    });
}
export function formulaXlsxHyperlink(target: string, sourcePath: string | undefined) {
    const destination = target.trim();
    if (!destination || /[\u0000-\u001F\u007F]/u.test(destination)) return undefined;
    if (destination.startsWith('#')) {
        const location = destination.slice(1);
        return location ? { kind: 'internal', location, activation: 'allowed' } : undefined;
    }
    const policy = classifyXlsxHyperlinkTarget(destination);
    let localPath: string | undefined;
    if (policy.activation === 'confirmation-required') {
        try {
            if (policy.scheme === 'file') localPath = localHyperlink(destination);
            else if (!policy.scheme && sourcePath) localPath = resolve(dirname(sourcePath), destination);
        } catch { /* Invalid or platform-specific local path. */ }
    }
    return { kind: 'external', target, ...policy, ...(localPath ? { localPath } : {}) };
}
function optionalAttribute(element: OoxmlXmlElement, name: string): string | undefined {
    return getOoxmlAttribute(element, undefined, name);
}
function rangesOverlap(left: ReturnType<typeof parseXlsxCellRangeReference>, right: ReturnType<typeof parseXlsxCellRangeReference>): boolean {
    return left.start.column <= right.end.column && left.end.column >= right.start.column
        && left.start.row <= right.end.row && left.end.row >= right.start.row;
}
