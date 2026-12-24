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
import type { PdfNameTreeEntrySnapshot, PdfNameTreeSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { collectPdfNameTree, pdfStructureRefSnapshot, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureValueType, } from './pdfDocumentStructureHelpers.js';
import { pdfStructureActionSnapshot } from './pdfActionStructure.js';
export function extractPdfNameTrees(document: PdfDocumentModel, namedDestinations: import('./pdfDestinationStructure.js').PdfNamedDestinations): PdfNameTreeSnapshot[] {
    const names = pdfStructureResolvedDict(document, document.catalog.entries.Names);
    if (!names) {
        return [];
    }
    return Object.entries(names.entries).flatMap(([name, treeValue]) => {
        const traversal = collectPdfNameTree(document, treeValue);
        if (traversal.entries.length === 0) {
            return [];
        }
        return [{
                name,
                ...(traversal.rootRef ? { rootRef: traversal.rootRef } : {}),
                nodes: traversal.nodes,
                entries: traversal.entries.map((entry) => {
                    const rawRef = isPdfRef(entry.value) ? entry.value : null;
                    const resolved = pdfStructureResolvedValue(document, entry.value);
                    const snapshot: PdfNameTreeEntrySnapshot = {
                        key: entry.name,
                        valueType: pdfStructureValueType(resolved),
                        ...(entry.sourceNodeRef ? { sourceNodeRef: entry.sourceNodeRef } : {}),
                        ...(entry.sourceNodeLimits ? { sourceNodeLimits: entry.sourceNodeLimits } : {}),
                        indexInNode: entry.indexInNode,
                        depth: entry.depth,
                    };
                    const ref = pdfStructureRefSnapshot(rawRef);
                    if (ref) {
                        snapshot.ref = ref;
                    }
                    const action = pdfStructureActionSnapshot(document, entry.value, namedDestinations);
                    if (action) {
                        snapshot.action = action;
                    }
                    return snapshot;
                }),
            }];
    });
}
