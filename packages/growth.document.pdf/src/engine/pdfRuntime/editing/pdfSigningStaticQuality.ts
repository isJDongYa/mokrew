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
import { type as osType } from 'node:os';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { writePdfWithFullCrossReference } from '@mokrew/document/pdf/document/pdfIncrementalUpdate';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { samePdfRef } from './pdfSessionMutationValues.js';
import { pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Entries = import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue['entries'];
type Ref = ReturnType<typeof pdfRef>;

export const staticQualitySubFilter = 'adbe.pkcs7.detached';
const checker = 'Mokrew.StaticSigQ';
// PDF/SigQ version 1 in the upper word. Increment the lower word when the checker changes.
const checkerRevision = 0x0001_0001;

export function staticSigningBuildProperties() {
  return pdfDict({ SigQ: pdfDict({ Name: pdfName(checker), R: checkerRevision, OS: [osType()] }) });
}

function entriesOf(value: unknown, allowed: string): Entries | undefined {
  if (!isPdfDict(value)) return undefined;
  const { entries } = value;
  const keys = allowed ? allowed.split(' ') : [];
  return Object.keys(entries).every(key => keys.includes(key)) ? entries : undefined;
}

function isName(value: unknown, name: string): boolean {
  return pdfNameValue(value) === name;
}

function rect(value: unknown): value is [number, number, number, number] {
  return isList(value) && value.length === 4
    && value.every(item => typeof item === 'number' && Number.isFinite(item) && Math.abs(item) <= 14_400);
}

function paintOnly(data: Buffer, pageWidth: number, pageHeight: number): boolean {
  if (data.length === 0 || data.length > 65_536) return false;
  const tokens = data.toString('latin1').replace(/^[\t\r\n ]+|[\t\r\n ]+$/gu, '').split(/[\t\r\n ]+/u);
  let operands: number[] = [];
  let path = false;
  let painted = false;
  for (const token of tokens) {
    if (/^[+-]?(?:\d{1,5}(?:\.\d{0,5})?|\.\d{1,5})$/u.test(token)) {
      if (operands.length === 4 || Math.abs(Number(token)) > 14_400) return false;
      operands.push(Number(token));
      continue;
    }
    if ((token === 'g' || token === 'rg') && !path) {
      if (operands.length !== (token === 'g' ? 1 : 3) || operands.some(value => value < 0 || value > 1)) return false;
    } else if (token === 're' && !path) {
      const [x, y, width, height] = operands;
      if (x === undefined || y === undefined || width === undefined || height === undefined
        || x < 0 || y < 0 || width <= 0 || height <= 0 || x + width > pageWidth || y + height > pageHeight) return false;
      path = true;
    } else if (token === 'f' && path && operands.length === 0) {
      path = false;
      painted = true;
    } else return false;
    operands = [];
  }
  return painted && !path && operands.length === 0;
}

function signingBuildMatches(value: unknown): boolean {
  const build = entriesOf(value, 'SigQ');
  const quality = entriesOf(build?.SigQ, 'Name R OS');
  return isName(quality?.Name, checker) && quality?.R === checkerRevision
    && isList(quality.OS) && quality.OS.length === 1 && quality.OS[0] === osType();
}

// This closed-world check only accepts PDF/SigQ 1-A's static vector subset.
// Every live object is assigned a role and the allowed dictionaries expose no active feature or external dependency.
function checkStaticRevision(model: PdfDocumentModel, fieldRef: Ref, signatureRef?: Ref): boolean {
  const original: Buffer = model.originalBytes;
  if (model.header.version !== '1.7' || model.header.span?.startOffset !== 0
    || original.length > 1_048_576 || !original.subarray(-6).equals(Buffer.from('%%EOF\n'))
    || model.xref.sections.length !== (signatureRef ? 2 : 1)
    || model.xref.sections.some((section: { kind: string }) => section.kind !== 'table')) return false;
  const visited = new Set<string>();
  const take = (value: unknown): unknown => {
    if (!isPdfRef(value)) return;
    const ref = value;
    if (ref.generationNumber !== 0) return;
    const key = objectKey(ref.objectNumber, ref.generationNumber);
    if (visited.has(key)) return;
    visited.add(key);
    return model.objects.get(key)?.value;
  };
  const trailer = entriesOf(model.trailer, signatureRef ? 'Size Root Prev' : 'Size Root');
  const catalog = entriesOf(take(trailer?.Root), 'Type Pages AcroForm');
  const pages = entriesOf(take(catalog?.Pages), 'Type Count Kids');
  const form = entriesOf(take(catalog?.AcroForm), 'Fields SigFlags');
  if (!isName(catalog?.Type, 'Catalog') || !isName(pages?.Type, 'Pages')
    || !isList(pages?.Kids) || pages.Kids.length === 0 || pages.Kids.length > 32 || pages.Count !== pages.Kids.length
    || !isList(form?.Fields) || form.Fields.length !== 1 || !samePdfRef(form.Fields[0], fieldRef)
    || (signatureRef ? form.SigFlags !== 3 : form.SigFlags!==undefined && form.SigFlags!==0 && form.SigFlags!==1 && form.SigFlags!==3)) return false;

  const widget = entriesOf(take(fieldRef), signatureRef ? 'Type Subtype FT T P Rect F V' : 'Type Subtype FT T P Rect F');
  if (!isName(widget?.Type, 'Annot') || !isName(widget?.Subtype, 'Widget') || !isName(widget?.FT, 'Sig')
    || widget?.F !== 2 || typeof widget.T !== 'string' || !/^[A-Za-z0-9_-]{1,64}$/u.test(widget.T)
    || !rect(widget.Rect) || widget.Rect.some(coordinate => coordinate !== 0)) return false;

  let matchedPage = false;
  for (const ref of pages.Kids) {
    const page = entriesOf(take(ref), 'Type Parent MediaBox Resources Contents Annots');
    if (!page || !isName(page.Type, 'Page') || !samePdfRef(page.Parent, catalog?.Pages)
      || !rect(page.MediaBox) || page.MediaBox[0] !== 0 || page.MediaBox[1] !== 0 || page.MediaBox[2] <= 0 || page.MediaBox[3] <= 0
      || !entriesOf(page.Resources, '')) return false;
    const value = take(page.Contents);
    if (!isPdfStream(value)) return false;
    const stream = value;
    if (entriesOf(stream.dict, 'Length')?.Length !== stream.data.length
      || !paintOnly(stream.data, page.MediaBox[2], page.MediaBox[3])) return false;
    if (samePdfRef(ref, widget.P)) {
      if (!isList(page.Annots) || page.Annots.length !== 1 || !samePdfRef(page.Annots[0], fieldRef)) return false;
      matchedPage = true;
    } else if (page.Annots !== undefined) return false;
  }

  if (signatureRef) {
    if (!samePdfRef(widget.V, signatureRef)) return false;
    const signature = entriesOf(take(signatureRef), 'Type Filter SubFilter M Name Reason ByteRange Contents Prop_Build');
    if (!isName(signature?.Type, 'Sig') || !isName(signature?.SubFilter, staticQualitySubFilter)
      || !signingBuildMatches(signature?.Prop_Build)) return false;
  }
  return matchedPage && visited.size === model.objects.size;
}

export function checkedStaticSigningSource(model: PdfDocumentModel, fieldRef: Ref): boolean {
  if (!checkStaticRevision(model, fieldRef)) return false;
  const root = model.trailer.entries.Root;
  if (!isPdfRef(root)) return false;
  const objects = [...model.objects.values()].map(object => ({
    ref: { kind: 'ref' as const, objectNumber: object.objectNumber, generationNumber: object.generationNumber }, value: object.value,
  }));
  // The ordinary parser recovers certain ambiguous structures. Requiring an exact canonical byte roundtrip also
  // checks classic xref offsets, duplicate keys, unreferenced syntax and both file boundaries for this subset.
  const canonical = writePdfWithFullCrossReference(objects, { Root: root }, '1.7');
  return canonical.equals(model.originalBytes);
}

export function checkedStaticSigningRevision(model: PdfDocumentModel, fieldRef: Ref, signatureRef: Ref): boolean {
  return checkStaticRevision(model, fieldRef, signatureRef);
}
