// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/metadataPackage.mjs
import { readXlsxPackageGraph, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
export const XLSX_SHEET_METADATA_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
export function ensureXlsxMetadataPart(entries, inspection, baseName, relationshipBase) {
    if (inspection.parts.metadata)
        return inspection.parts.metadata;
    const directory = path.posix.dirname(inspection.parts.workbook);
    let partPath = path.posix.join(directory, 'metadata', `${baseName}.xml`);
    for (let suffix = 1; entries.has(partPath); suffix += 1) {
        if (suffix > 999_999)
            throw new Error('Unable to allocate an XLSX metadata part path');
        partPath = path.posix.join(directory, 'metadata', `${baseName}${suffix}.xml`);
    }
    writeXlsxTemplatePart(entries, partPath, `<metadata xmlns="${inspection.profile.spreadsheetml}"/>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: XLSX_SHEET_METADATA_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships ?? [];
    updateOoxmlRelationships(entries, inspection.parts.workbook, {
        upsert: [{
                id: allocateXlsxRelationshipId(relationships.map(({ id }) => id), relationshipBase),
                type: `${inspection.profile.documentRelationships}/sheetMetadata`,
                target: path.posix.relative(path.posix.dirname(inspection.parts.workbook), partPath),
                targetMode: 'Internal',
            }],
    }, xlsxPartDrafts(entries));
    return partPath;
}
export function allocateXlsxPartPath(entries, directory, baseName) {
    let partPath = path.posix.join(directory, `${baseName}.xml`);
    for (let suffix = 1; entries.has(partPath); suffix += 1) {
        if (suffix > 999_999)
            throw new Error(`Unable to allocate XLSX part path for ${baseName}`);
        partPath = path.posix.join(directory, `${baseName}${suffix}.xml`);
    }
    return partPath;
}
export function allocateXlsxRelationshipId(existingIds, base) {
    const existing = new Set(existingIds);
    if (!existing.has(base))
        return base;
    for (let suffix = 1; suffix < 1_000_000; suffix += 1) {
        const candidate = `${base}${suffix}`;
        if (!existing.has(candidate))
            return candidate;
    }
    throw new Error('Unable to allocate an XLSX relationship id');
}
