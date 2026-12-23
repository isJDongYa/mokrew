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
