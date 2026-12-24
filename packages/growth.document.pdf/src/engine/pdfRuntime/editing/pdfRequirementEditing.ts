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
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { isPdfDict, isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type PdfModel = ReturnType<typeof parsePdfDocumentModel>;

export function planPdfRequirementPenalty(model: PdfModel, command: { index: number; penalty: number }) {
    if (!(Number(effectivePdfVersion(model))>=2)) {
        throw new Error('PDF requirement penalties require PDF 2.0.');
    }
    const { index, penalty } = command;
    if (!Number.isSafeInteger(index) || index<0 || !Number.isSafeInteger(penalty) || penalty<0 || penalty>100) {
        throw new RangeError('Choose an existing PDF requirement and an integer penalty from 0 to 100.');
    }
    const requirements = model.resolve(model.catalog.entries.Requirements);
    const raw = Array.isArray(requirements) ? requirements[index] : undefined;
    const requirement = model.resolve(raw);
    const root = model.trailer.entries.Root;
    if (!Array.isArray(requirements) || !isPdfDict(requirement) || !isPdfName(model.resolve(requirement.entries.S)) || !isPdfRef(root)) {
        throw new Error('The selected PDF requirement is unavailable.');
    }
    const next = requirements.slice();
    next[index] = pdfDict({...requirement.entries,Penalty:penalty});
    return { objects:[{ref:root,value:pdfDict({...model.catalog.entries,Requirements:next})}] };
}
