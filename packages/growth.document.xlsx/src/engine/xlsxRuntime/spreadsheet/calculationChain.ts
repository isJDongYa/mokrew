// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/calculationChain.mjs
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { opcPartComparisonKey } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { inspectXlsxPackage } from './package.js';
import { applyXlsxCalculationPropertiesEdit, parseXlsxWorkbookModel } from './workbookModel.js';
const CALC_CHAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';
export function invalidateXlsxCalculationChain(entries) {
    const changed = new Set(deleteCalculationChainPart(entries));
    for (const partPath of applyXlsxCalculationPropertiesEdit(entries, {
        fullCalculationOnLoad: true,
        calculationCompleted: false,
        calculateOnSave: true,
        forceFullCalculation: true,
    }))
        changed.add(partPath);
    return Object.freeze([...changed].sort());
}
export function deleteXlsxCalculationChain(entries) {
    return invalidateXlsxCalculationChain(entries);
}
export function rebuildXlsxCalculationChain(entries) {
    const inspection = inspectXlsxPackage(entries);
    const model = parseXlsxWorkbookModel(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const formulas = model.sheets.flatMap((sheet) => {
        if (sheet.kind !== 'worksheet')
            return [];
        if (sheet.sheetId > 65_534) {
            throw new Error(`XLSX calculation chain cannot represent sheet id ${sheet.sheetId} for ${sheet.name}`);
        }
        const document = processMarkupCompatibility(readXlsxPartTree(entries, sheet.partPath), SUPPORTED_XLSX_NAMESPACES);
        return findOoxmlElements(document, inspection.profile.spreadsheetml, 'c')
            .filter((cell) => firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'f') !== undefined)
            .map((cell) => ({
            sheetId: sheet.sheetId,
            cell: requiredCellReference(cell, sheet.name),
        }))
            .sort(compareFormulaCells);
    });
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
    const body = formulas.map(({ sheetId, cell }, index) => `<c r="${cell}"${index === 0 || formulas[index - 1].sheetId !== sheetId ? ` i="${sheetId}"` : ''}/>`).join('');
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
function deleteCalculationChainPart(entries) {
    const inspection = inspectXlsxPackage(entries);
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships
        .filter(({ type }) => type === `${inspection.profile.documentRelationships}/calcChain`) ?? [];
    if (relationships.length > 1)
        throw new Error('XLSX workbook has multiple calculation chain relationships');
    const changed = new Set();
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
function allocateCalculationChainPath(entries, workbookPart) {
    const base = path.posix.join(path.posix.dirname(workbookPart), 'calcChain.xml');
    if (!entries.has(base))
        return base;
    let suffix = 2;
    while (entries.has(path.posix.join(path.posix.dirname(workbookPart), `calcChain-${suffix}.xml`)))
        suffix += 1;
    return path.posix.join(path.posix.dirname(workbookPart), `calcChain-${suffix}.xml`);
}
function allocateRelationshipId(packageModel, workbookPart) {
    const used = new Set(packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === workbookPart)?.relationships.map(({ id }) => id) ?? []);
    let suffix = 1;
    while (used.has(`rIdMokrewCalcChain${suffix}`))
        suffix += 1;
    return `rIdMokrewCalcChain${suffix}`;
}
function requiredCellReference(cell, sheetName) {
    const reference = (getOoxmlAttribute(cell, undefined, 'r') ?? '').toUpperCase();
    if (!/^([A-Z]{1,3})([1-9]\d*)$/u.test(reference)) {
        throw new Error(`XLSX formula cell reference is invalid in ${sheetName}: ${reference || '<empty>'}`);
    }
    return reference;
}
function compareFormulaCells(left, right) {
    const address = (value) => {
        const match = /^([A-Z]+)(\d+)$/u.exec(value);
        let column = 0;
        for (const character of match[1])
            column = column * 26 + character.charCodeAt(0) - 64;
        return { row: Number(match[2]), column };
    };
    const a = address(left.cell);
    const b = address(right.cell);
    return a.row - b.row || a.column - b.column;
}
