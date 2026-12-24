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
import type { XlsxPackageInspection } from './spreadsheetTypes.js';
import { readXlsxPackageGraph, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
export const XLSX_SHEET_METADATA_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
export function ensureXlsxMetadataPart(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection, baseName: string, relationshipBase: string): string {
    if (inspection.parts.metadata)
        return inspection.parts.metadata;
    const directory = path.posix.dirname(inspection.parts.workbook);
    const partPath = allocateXlsxPartPath(entries, path.posix.join(directory, 'metadata'), baseName);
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
export function allocateXlsxPartPath(entries: { has(name: string): boolean }, directory: string, baseName: string): string {
    let partPath = path.posix.join(directory, `${baseName}.xml`);
    for (let suffix = 1; entries.has(partPath); suffix += 1) {
        if (suffix > 999_999)
            throw new Error(`Unable to allocate XLSX part path for ${baseName}`);
        partPath = path.posix.join(directory, `${baseName}${suffix}.xml`);
    }
    return partPath;
}
// The same allocator is used when materializing a newly authored error cache.
export function xlsxErrorCacheParts(ast: {source:import('../ast/packageSource.js').XlsxPackageSource;metadataCatalog?:import('./spreadsheetTypes.js').XlsxMetadataModel}) {
    const prior = ast.metadataCatalog;
    const workbook = ast.source.workbookPart;
    const base = path.posix.dirname(workbook);
    const entries = new Set(ast.source.parts.map((part) => part.path));
    const rels = (part: string) => path.posix.join(path.posix.dirname(part), '_rels', path.posix.basename(part)+'.rels');
    const metadata = prior?.partPath ?? allocateXlsxPartPath(entries,path.posix.join(base,'metadata'),'rich-values');
    const catalog = prior?.richValues?.parts;
    if (catalog) return [metadata,catalog.data,catalog.structure];
    const directory = path.posix.join(base,'richData');
    const data = allocateXlsxPartPath(entries,directory,'rich-values');
    return [metadata,data,allocateXlsxPartPath(entries,directory,'rich-value-structures'),
        '[Content_Types].xml',rels(metadata),rels(data),rels(workbook)];
}
export function allocateXlsxRelationshipId(existingIds: readonly string[], base: string): string {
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
