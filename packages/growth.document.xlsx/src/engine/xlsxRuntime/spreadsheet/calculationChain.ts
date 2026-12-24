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
import type { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { hasChainPayload, refuseChainRewrite } from './chainPayload.js';
import { inspectXlsxPartTree, readXlsxPackageGraph, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { opcPartComparisonKey } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { inspectXlsxPackage } from './package.js';
import { planXlsxCalculationChain } from './formulaCalculation.js';
import { applyXlsxCalculationPropertiesEdit } from './workbookModel.js';
const CALC_CHAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';
export function invalidateXlsxCalculationChain(entries: Map<string, Uint8Array>, keepOrder = false): readonly string[] {
    const changed = new Set(keepOrder ? [] : deleteCalculationChainPart(entries));
    for (const partPath of applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: true,
        calculationCompleted: false,
        calculateOnSave: true,
        forceFullCalculation: true,
    }))
        changed.add(partPath);
    return Object.freeze([...changed].sort());
}
export function deleteXlsxCalculationChain(entries: Map<string, Uint8Array>): readonly string[] {
    return invalidateXlsxCalculationChain(entries);
}
export function rebuildXlsxCalculationChain(entries: Map<string, Uint8Array>): readonly string[] {
    const inspection = inspectXlsxPackage(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const formulas = planXlsxCalculationChain(entries);
    const changed = new Set(deleteCalculationChainPart(entries));
    if (formulas.length === 0) {
        for (const partPath of applyXlsxCalculationPropertiesEdit(entries, {
            fullCalculationOnLoad: false,
            calculationCompleted: true,
            calculateOnSave: true,
            forceFullCalculation: false,
        }))
            changed.add(partPath);
        return Object.freeze([...changed].sort());
    }
    const partPath = inspection.parts.calcChain
        ?? allocateCalculationChainPath(entries, inspection.parts.workbook);
    const previousRelationship = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships
        .find(({ type }) => type === `${inspection.profile.documentRelationships}/calcChain`);
    const relationshipId = previousRelationship?.id ?? allocateRelationshipId(packageModel, inspection.parts.workbook);
    const body = formulas.map(({ sheetId, cell, array }, index) => `<c r="${cell}"${index === 0 || itemAt(formulas, index - 1).sheetId !== sheetId ? ` i="${sheetId}"` : ''}${array ? ' a="1"' : ''}/>`).join('');
    writeXlsxTemplatePart(entries, partPath, `<calcChain xmlns="${inspection.profile.spreadsheetml}">${body}</calcChain>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: CALC_CHAIN_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries, inspection.parts.workbook, {
        upsert: [{
                id: relationshipId,
                type: `${inspection.profile.documentRelationships}/calcChain`,
                target: path.posix.relative(path.posix.dirname(inspection.parts.workbook), partPath),
                targetMode: 'Internal',
            }],
    }, xlsxPartDrafts(entries));
    changed.add(partPath);
    for (const part of applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: true,
        calculationCompleted: false,
        calculateOnSave: true,
        forceFullCalculation: true,
    }))
        changed.add(part);
    return Object.freeze([...changed].sort());
}
function deleteCalculationChainPart(entries: Map<string, Uint8Array>): readonly string[] {
    const inspection = inspectXlsxPackage(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships
        .filter(({ type }) => type === `${inspection.profile.documentRelationships}/calcChain`) ?? [];
    if (relationships.length > 1)
        throw new Error('XLSX workbook has multiple calculation chain relationships');
    const path = inspection.parts.calcChain;
    if (path && hasChainPayload(inspectXlsxPartTree(entries,path))) refuseChainRewrite(path);
    const changed = new Set<string>();
    const relationship = relationships[0];
    if (relationship) {
        const receipt = updateOoxmlRelationships(entries, inspection.parts.workbook, { removeIds: [relationship.id] }, xlsxPartDrafts(entries));
        receipt.changedParts.forEach((part) => changed.add(part));
    }
    if (inspection.parts.calcChain) {
        entries.delete(inspection.parts.calcChain);
        changed.add(inspection.parts.calcChain);
        // A scalar edit invalidates the calculation chain only. OPC allows
        // unused defaults, including ones authored by other producers.
        const key = opcPartComparisonKey(inspection.parts.calcChain);
        const declared = Object.keys(packageModel.contentTypes.overrides)
            .find(part => opcPartComparisonKey(part.slice(1)) === key);
        if (declared && updateOoxmlContentTypes(entries, { overrides: { [declared]: null } }, xlsxPartDrafts(entries)).changed)
            changed.add('[Content_Types].xml');
    }
    return Object.freeze([...changed].sort());
}
function allocateCalculationChainPath(entries: Map<string, Uint8Array>, workbookPart: string): string {
    const base = path.posix.join(path.posix.dirname(workbookPart), 'calcChain.xml');
    if (!entries.has(base))
        return base;
    let suffix = 2;
    while (entries.has(path.posix.join(path.posix.dirname(workbookPart), `calcChain-${suffix}.xml`)))
        suffix += 1;
    return path.posix.join(path.posix.dirname(workbookPart), `calcChain-${suffix}.xml`);
}
function allocateRelationshipId(packageModel: ReturnType<typeof parseOoxmlPackageModel>, workbookPart: string): string {
    const used = new Set(packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === workbookPart)?.relationships.map(({ id }) => id) ?? []);
    let suffix = 1;
    while (used.has(`rIdMokrewCalcChain${suffix}`))
        suffix += 1;
    return `rIdMokrewCalcChain${suffix}`;
}
