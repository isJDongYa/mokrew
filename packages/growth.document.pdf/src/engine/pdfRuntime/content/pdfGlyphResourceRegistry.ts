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
import type { PdfGlyphPathCommandSnapshot, PdfGlyphResourceRegistry } from '../pdfTypes.js';
function compactNumber(value: number): number {
    return Number.isFinite(value) ? Number(value.toFixed(4)) : 0;
}
function packGlyphPath(path: PdfGlyphPathCommandSnapshot[]): number[] {
    const packed: number[] = [];
    for (const command of path) {
        if (command.type === 'moveTo') {
            packed.push(0, compactNumber(command.x), compactNumber(command.y));
        }
        else if (command.type === 'lineTo') {
            packed.push(1, compactNumber(command.x), compactNumber(command.y));
        }
        else if (command.type === 'curveTo') {
            packed.push(2, compactNumber(command.x1), compactNumber(command.y1), compactNumber(command.x2), compactNumber(command.y2), compactNumber(command.x3), compactNumber(command.y3));
        }
        else {
            packed.push(3);
        }
    }
    return packed;
}
export function createPdfGlyphResourceRegistry(): PdfGlyphResourceRegistry {
    const glyphIndices = new Map<string, number>();
    const glyphPaths: number[][] = [];
    return {
        get version() {
            return glyphPaths.length;
        },
        addGlyphPathResource: (params) => {
            const key = [params.fontResourceId, params.sourceKey, String(params.glyphIndex)].join(':');
            const existing = glyphIndices.get(key);
            if (existing !== undefined) {
                return existing;
            }
            const glyphIndex = glyphPaths.length;
            glyphIndices.set(key, glyphIndex);
            glyphPaths.push(packGlyphPath(params.path));
            return glyphIndex;
        },
        snapshot: () => ({
            glyphOffset: 0,
            glyphVersion: glyphPaths.length,
            glyphPaths: [...glyphPaths],
        }),
        snapshotSince: (version) => {
            const glyphOffset = Number.isSafeInteger(version)
                && version >= 0
                && version <= glyphPaths.length
                ? version
                : 0;
            return {
                glyphOffset,
                glyphVersion: glyphPaths.length,
                glyphPaths: glyphPaths.slice(glyphOffset),
            };
        },
    };
}
