export interface PdfDictValue {
  kind: 'dict';
  entries: Record<string, PdfValue>;
}

export type PdfValue =
  | null
  | boolean
  | number
  | string
  | PdfNameValue
  | PdfRefValue
  | PdfKeywordValue
  | PdfDictValue
  | PdfStreamValue
  | PdfArrayValue;

export interface PdfNameValue {
  kind: 'name';
  value: string;
}

export interface PdfRefValue {
  kind: 'ref';
  objectNumber: number;
  generationNumber: number;
}

export interface PdfKeywordValue {
  kind: 'keyword';
  value: string;
}

export interface PdfStreamValue {
  kind: 'stream';
  dict: PdfDictValue;
  data: Buffer;
  source?: PdfStreamSource;
}

export interface PdfStreamSource {
  declaredLength: number;
  lineBreak: 'LF' | 'CRLF' | 'CR';
  objectSpan: PdfSourceSpan;
  dictionarySpan: PdfSourceSpan;
  streamKeywordSpan: PdfSourceSpan;
  dataSpan: PdfSourceSpan;
  endstreamSpan: PdfSourceSpan;
}

export interface PdfSourceSpan {
  startOffset: number;
  endOffset: number;
}

export type PdfArrayValue = PdfValue[];

export interface PdfIndirectObject {
  objectNumber: number;
  generationNumber: number;
  value: PdfValue;
}
