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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
// ISO 32000-2 clause 12.7.8. Import field values from the FDF root only.
import { inspectPdfSignatureReference } from './pdfSignatureReferences.js';
import { parsePdfObjectGraphFromXref } from '@mokrew/document/pdf/document/pdfObjectGraph';
import { parsePdfCrossReference } from './pdfXref.js';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { parsePdfIndirectObjectAt } from '@mokrew/document/pdf/syntax/objectParser/pdfIndirectObjectParser';
import { matchesPdfKeyword, skipPdfTrivia } from '@mokrew/document/pdf/syntax/objectParser/pdfStreamBoundaries';
import { isPdfDict, isPdfKeyword, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { validatePdfExchangeIds } from './pdfXfdf.js';
import { decodePdfStreamData } from '../filters/pdfFilters.js';

const maxFields = 4_096;
const maxDepth = 40;
const maxBytes = 8_000_000;

export function isPdfFdfFormData(bytes: Buffer<ArrayBuffer>) {
    return /^%FDF-1\.\d(?:[\r\n]|$)/u.test(bytes.toString('latin1',0,16));
}

function graphWithoutXref(bytes: Buffer<ArrayBuffer>) {
    const source = bytes.toString('latin1');
    let cursor = skipPdfTrivia(bytes,0);
    const objects = new Map<string, {value: PdfValue}>();
    while (cursor < bytes.length && !matchesPdfKeyword(bytes,cursor,'trailer')) {
        const parser = new PdfObjectParser(source,cursor,{maxDepth});
        const objectNumber = parser.readValue();
        const generationNumber = parser.readValue();
        const header = parser.readValue();
        if (typeof objectNumber !== 'number' || !Number.isSafeInteger(objectNumber) || objectNumber < 1
            || typeof generationNumber !== 'number' || !Number.isSafeInteger(generationNumber)
            || generationNumber < 0 || generationNumber > 65_535 || !isPdfKeyword(header) || header.value !== 'obj') {
            throw new TypeError('Invalid FDF indirect-object header');
        }
        let value = parser.readValue();
        const end = skipPdfTrivia(bytes,parser.position());
        if (matchesPdfKeyword(bytes,end,'stream')) {
            const parsed = parsePdfIndirectObjectAt(bytes,cursor,{maxDepth});
            if (!parsed) throw new TypeError('Invalid FDF stream object');
            value = parsed.value;
            cursor = parsed.endOffset;
        } else if (matchesPdfKeyword(bytes,end,'endobj')) cursor = end+6;
        else throw new TypeError('FDF object has no endobj marker');
        const key = objectKey(objectNumber,generationNumber);
        if (objects.has(key)) throw new TypeError('Duplicate FDF object reference');
        if (objects.size >= maxFields) throw new RangeError('FDF contains too many objects');
        objects.set(key,{ value });
        cursor = skipPdfTrivia(bytes,cursor);
    }
    if (!matchesPdfKeyword(bytes,cursor,'trailer')) throw new TypeError('FDF trailer is missing');
    const trailer = new PdfObjectParser(source,cursor+7,{maxDepth}).readValue();
    return {objects,trailer};
}

export function parsePdfFdfFields(bytes: Uint8Array,model: PdfDocumentModel) {
    return readPdfFdfDocument(Buffer.from(bytes),model).fields;
}

export function readPdfFdfDocument(bytes: Buffer<ArrayBuffer>,model: PdfDocumentModel) {
    if (!isPdfFdfFormData(bytes) || bytes.length > maxBytes) throw new TypeError('A valid FDF form-data file is required');
    const xref = parsePdfCrossReference(bytes);
    const {objects,trailer} = xref.sections.length
        ? {...parsePdfObjectGraphFromXref(bytes,xref),trailer:xref.trailer} : graphWithoutXref(bytes);
    if (!isPdfDict(trailer) || trailer.entries.Encrypt !== undefined || !isPdfRef(trailer.entries.Root)) {
        throw new TypeError('The FDF root is missing or encrypted');
    }
    function resolve(value: PdfValue | undefined,depth=0): PdfValue | undefined {
        if (depth > maxDepth) throw new TypeError('Cyclic FDF object reference');
        return isPdfRef(value) ? resolve(objects.get(objectKey(value.objectNumber,value.generationNumber))?.value,depth+1) : value;
    }
    const catalog = resolve(trailer.entries.Root);
    const fdf = isPdfDict(catalog) ? resolve(catalog.entries.FDF) : undefined;
    if (!isPdfDict(catalog) || !isPdfDict(fdf)) throw new TypeError('The FDF catalog is missing');
    if(fdf.entries.ID!==undefined){
        const rawIds = resolve(fdf.entries.ID);
        const ids = isList(rawIds) ? rawIds.map(id => resolve(id)) : [];
        if (ids.length !== 2 || !ids.every(id => typeof id === 'string')) throw new Error('FDF 文档标识无效。');
        validatePdfExchangeIds(model,ids.map(id=>Buffer.from(id,'latin1').toString('hex')));
    }
    const fields = new Map<string, string[]>();
    const visited = new Set<PdfDictValue>();
    let fieldCount = 0;
    function text(value: PdfValue) {
        const resolved = resolve(value);
        if (isPdfStream(resolved)) {
            const bytes = decodePdfStreamData(resolved.data,resolved.dict,{limits:{maxDecodedBytes:256_000}});
            return pdfStructureStringValue(bytes.toString('latin1'));
        }
        return pdfStructureStringValue(resolved) ?? pdfNameValue(resolved) ?? undefined;
    }
    function visit(pointer: PdfValue,parent: string,depth: number) {
        if (depth > maxDepth || ++fieldCount > maxFields) throw new RangeError('FDF field graph exceeds resource limits');
        const field = resolve(pointer);
        if (!isPdfDict(field) || visited.has(field)) throw new TypeError('Invalid or cyclic FDF field');
        visited.add(field);
        const partial = pdfStructureStringValue(resolve(field.entries.T));
        if (!partial) throw new TypeError('FDF field name is missing');
        const name = parent ? parent+'.'+partial : partial;
        const raw = resolve(field.entries.V);
        if (raw != null) {
            const values = (isList(raw) ? raw : [raw]).map(text);
            if (!values.every(value=>value!==undefined)) throw new TypeError('Invalid FDF form value for '+name);
            if (fields.has(name)) throw new TypeError('Duplicate FDF field '+name);
            fields.set(name,values);
        }
        const children = resolve(field.entries.Kids);
        if (children !== undefined && !isList(children)) throw new TypeError('Invalid FDF child field array');
        for (const child of children ?? []) visit(child,name,depth+1);
    }
    const roots = resolve(fdf.entries.Fields);
    if (roots !== undefined && !isList(roots)) throw new TypeError('Invalid FDF root field array');
    for (const root of roots ?? []) visit(root,'',0);
    const declared=Number(pdfNameValue(resolve(catalog.entries.Version)));
    const header=Number(bytes.toString('latin1',5,8));
    const version=Number.isFinite(declared)?Math.max(declared,header):header;
    let signature: { state:'malformed'|'unverified'; entries:ReturnType<typeof inspectPdfSignatureReference>[]; issues:{ index?:number; field:string; reason:string }[] } | undefined;
    if (catalog.entries.Sig!=null) {
        const dictionary=resolve(catalog.entries.Sig);
        const references=isPdfDict(dictionary)?resolve(dictionary.entries.Reference):undefined;
        const context={resolve,root:trailer.entries.Root,bytes,version,fdf:true};
        const entries=isList(references)?references.slice(0,maxFields).map(pointer=>
            inspectPdfSignatureReference(context,resolve(pointer))):[];
        const issues: {index?:number; field:string; reason:string}[]=entries.flatMap((item,index)=>item.issues.map(problem=>({...problem,index})));
        if (!entries.length || isList(references) && references.length>maxFields) issues.push({field:'Reference',reason:'count'});
        signature={state:issues.length?'malformed':'unverified',entries,issues};
    }
    return {fields,version,signature};
}
