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
import type { PdfFontDefinition, PdfFontSnapshot, PdfPageFontResolver, PdfTextOperationState } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfFontDefinition, } from '../font/pdfFontDefinition.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, } from '@mokrew/document/pdf/syntax/pdfValues';
export function createPdfPageFontResolver(input: {
  objects: Map<string, PdfIndirectObject>;
  resourceStack: PdfDictValue[];
  textOperationState: PdfTextOperationState;
  currentResources(): PdfDictValue; environmentBonds?: import('../pdfTypes.js').PdfEnvironment }): PdfPageFontResolver {
    const embeddedFonts = new Map<string, PdfFontSnapshot>();
    const fontDefinitions = new Map<string, PdfFontDefinition>();
    const directFonts = new WeakMap<PdfDictValue,number>();
    return {
        currentFont() {
            const {fontName,fontReference}=input.textOperationState.textState;
            const fontResources = dictFromValue(dictValue(input.objects, input.currentResources(), 'Font'));
            const rawFontValue = fontReference ?? fontResources?.entries[fontName];
            const fontRef = isPdfRef(rawFontValue) ? rawFontValue : null;
            const fontDict=rawFontValue===undefined ? null : dictFromValue(resolvePdfValue(input.objects,rawFontValue));
            // Sibling Form XObjects at the same nesting depth may both
            // declare a direct /F1 with unrelated encodings.
            if (!fontRef && fontDict && !directFonts.has(fontDict)) directFonts.set(fontDict,fontDefinitions.size);
            const cacheKey = fontRef
                ? `${fontRef.objectNumber}:${fontRef.generationNumber}:${fontName}`
                : `direct:${fontDict ? directFonts.get(fontDict) : undefined}:${fontName}`;
            const cached = fontDefinitions.get(cacheKey);
            if (cached) {
                return cached;
            }
            const definition = createPdfFontDefinition(
                input.objects,
                fontName,
                fontDict,
                fontRef,
                input.environmentBonds,
            );
            if (definition.embeddedFont) {
                embeddedFonts.set(definition.embeddedFont.resourceId, definition.embeddedFont);
            }
            fontDefinitions.set(cacheKey, definition);
            return definition;
        },
        fonts() {
            return Array.from(embeddedFonts.values());
        },
    };
}
