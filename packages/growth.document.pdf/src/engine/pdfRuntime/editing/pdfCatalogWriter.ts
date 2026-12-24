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
import type { PdfDictValue, PdfNameValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';

export type Entries=PdfDictValue['entries'];

export interface PendingWriter {
    pendingDict(ref:PdfRefValue):PdfDictValue|null;
    replaceEntries(ref:PdfRefValue, entries:Entries):void;
}

export interface CatalogWriter extends PendingWriter {
    model:PdfDocumentModel;
}

export interface ObjectWriter {
    model:PdfDocumentModel;
    nextRef():PdfRefValue;
    addObject(ref:PdfRefValue,value:PdfValue):void;
}

export interface CatalogBuilders {
    name(value:string):PdfNameValue;
    dict(entries:Entries):PdfDictValue;
}
