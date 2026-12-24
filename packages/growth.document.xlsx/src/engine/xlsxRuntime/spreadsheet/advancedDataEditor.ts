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
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxAdvancedDataCatalog } from './advancedData.js';

export function disableXlsxExternalRefresh(entries: OoxmlArchiveEntries) {
    const before = snapshotXlsxPartState(entries);
    const inspection = inspectXlsxPackage(entries);
    const packageModel = readXlsxPackageGraph(entries);
    for (const { relationships } of packageModel.relationshipSets) {
        for (const relationship of relationships) {
            if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget))
                continue;
            const kind = relationship.type.split('/').pop();
            if (!kind || !['connections', 'pivotCacheDefinition', 'queryTable'].includes(kind))
                continue;
            disablePart(entries as Map<string, Uint8Array>, relationship.resolvedTarget, inspection.profile.spreadsheetml, kind);
        }
    }
    parseXlsxAdvancedDataCatalog(entries, inspection);
    return Object.freeze(diffXlsxPartState(before, entries));
}

function disablePart(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string, kind: string | undefined) {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri)
        throw new Error(`XLSX ${kind} root is invalid: ${partPath}`);
    const targets = kind === 'connections' ? childOoxmlElements(root, namespaceUri, 'connection') : [root];
    for (const element of targets) {
        setOoxmlAttribute(element, ooxmlName('', 'refreshOnLoad', ''), '0');
        if (kind === 'connections') {
            setOoxmlAttribute(element, ooxmlName('', 'background', ''), '0');
            setOoxmlAttribute(element, ooxmlName('', 'keepAlive', ''), '0');
        }
        if (kind === 'queryTable')
            setOoxmlAttribute(element, ooxmlName('', 'backgroundRefresh', ''), '0');
    }
    writeXlsxPartTree(entries, partPath, document);
}
