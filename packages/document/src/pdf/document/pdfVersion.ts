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
import type { PdfDictValue, PdfValue } from '../syntax/valueTypes.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
export function parsePdfDocumentHeader(buffer: Buffer) {
    const source = buffer.toString('latin1', 0, Math.min(buffer.length, 1024));
    const marker = /(?:^|[\r\n])(%PDF-(\d+\.\d+))(?=[\x00\t\n\f\r ]|$)/u.exec(source);
    if (!marker) return { version: 'unknown' };
    const endOffset = marker.index + marker[0].length;
    return { version: itemAt(marker, 2), span: { startOffset: endOffset - itemAt(marker, 1).length, endOffset } };
}

export function versionParts(value: string | null | undefined) {
    const parts = /^(\d+)\.(\d+)$/u.exec(value ?? '');
    return parts ? [Number(parts[1]), Number(parts[2])] as const : null;
}
export function versionIsHigher(candidate: string | null, current: string) {
    const next = versionParts(candidate);
    const prior = versionParts(current);
    return next && (!prior || next[0] > prior[0] || next[0] === prior[0] && next[1] > prior[1]);
}
type VersionSource = {
    header: { version: string };
    catalog: PdfDictValue;
    resolve(value: PdfValue | undefined): PdfValue | undefined;
};

export function pdfVersionDeclarations(document: VersionSource) {
    const headerVersion = document.header.version;
    const catalogVersion = pdfNameValue(document.resolve(document.catalog.entries.Version));
    const fromCatalog = versionIsHigher(catalogVersion, headerVersion);
    return { headerVersion, catalogVersion,
        versionSource: fromCatalog ? 'catalog' : 'header',
        effectiveVersion: fromCatalog ? catalogVersion : headerVersion };
}
export function effectivePdfVersion(document: VersionSource) {
    return pdfVersionDeclarations(document).effectiveVersion;
}
