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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { isPdfDocumentTimestamp } from './pdfSignatureMembers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfDictValue, isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type Entry = PdfDictValue;
type Field = { key?: string; name?: string; label?: string; value: unknown };
type ResolvedSignature = { key?: string; value?: Entry; field?: Field };
export type PdfSignatureRules = {
  kind: 'certification' | 'approval' | 'timestamp' | 'usage-rights' | 'unbound';
  permission?: 1 | 2 | 3;
  fieldLocks: { action: 'All' | 'Include' | 'Exclude'; fields: string[] }[];
  usageRights?: { version?: string; message?: string; permissions: Record<string, string[]> };
};

function refKey(value: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue): string;
function refKey(value: unknown): string | undefined;
function refKey(value: unknown): string | undefined {
  return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber) : undefined;
}

function entries(document: PdfDocumentModel, value: unknown): Entry['entries'] | undefined {
  const resolved: unknown = document.resolve(value);
  return isPdfDict(resolved) ? resolved.entries : undefined;
}

function text(document: PdfDocumentModel, raw: unknown): string | undefined {
  const value = pdfStructureStringValue(document.resolve(raw));
  return typeof value === 'string' ? value : undefined;
}

function items(document: PdfDocumentModel, raw: unknown): unknown[] {
  const value: unknown = document.resolve(raw);
  return isList(value) ? value : [];
}

export function locatePdfSignatureFields(document: PdfDocumentModel): Field[] {
  const fields: Field[] = [];
  const visited = new Set<string>();
  function visit(field: unknown, parentName: string | undefined, inheritedType: string | undefined, depth: number, inheritedValue?:unknown): void {
    if (depth > 40) return;
    const key = refKey(field);
    if (key && visited.has(key)) return;
    if (key) visited.add(key);
    const member = entries(document, field);
    if (!member) return;
    const type = pdfNameValue(document.resolve(member.FT)) ?? inheritedType;
    const partial = text(document, member.T);
    const name = [parentName, partial].filter(Boolean).join('.') || undefined;
    const childFields = items(document, member.Kids).filter(child => {
      const candidate = entries(document, child);
      return candidate && (pdfNameValue(document.resolve(candidate.Subtype)) !== 'Widget'
        || candidate.T !== undefined || candidate.FT !== undefined || candidate.V !== undefined || candidate.Kids !== undefined);
    });
    const value=member.V??inheritedValue;
    if (type === 'Sig' && childFields.length === 0)
      fields.push({ ...(key !== undefined && { key }), ...(name !== undefined && { name }), ...optionalField('label', text(document, member.TU)), value });
    for (const child of childFields) visit(child, name, type, depth + 1, value);
  }
  const acroForm = entries(document, document.catalog.entries.AcroForm);
  for (const field of items(document, acroForm?.Fields)) visit(field, undefined, undefined, 0);
  return fields;
}

export function locatePdfSignatures(document: PdfDocumentModel): ResolvedSignature[] {
  const found: ResolvedSignature[] = [];
  const encountered = new Set<string>();
  const add = (raw: unknown, field?: Field) => {
    const key = refKey(raw);
    if (key && encountered.has(key)) return;
    if (key) encountered.add(key);
    const value = document.resolve(raw);
    found.push({ ...(key !== undefined && { key }), ...(field !== undefined && { field }), ...(isPdfDict(value) ? { value } : {}) });
  };
  for (const field of locatePdfSignatureFields(document)) add(field.value, field);
  const perms = entries(document, document.catalog.entries.Perms);
  if (perms?.DocMDP) add(perms.DocMDP);
  if (perms?.UR) add(perms.UR);
  if (perms?.UR3) add(perms.UR3);
  for (const [key, indirect] of document.objects) {
    if (encountered.has(key) || !isPdfDict(indirect.value)) continue;
    const type = pdfNameValue(indirect.value.entries.Type);
    if (type === 'Sig' || type === 'DocTimeStamp') found.push({ key, value: indirect.value });
  }
  return found;
}

export function pdfSignatureRules(document: PdfDocumentModel, key: string, signature: Entry, bound: boolean): PdfSignatureRules {
  if (isPdfDocumentTimestamp(signature.entries)) return {kind: 'timestamp', fieldLocks: []};
  const permissions = entries(document, document.catalog.entries.Perms);
  const referencedDocMdp = refKey(permissions?.DocMDP) === key;
  const references = items(document, signature.entries.Reference)
    .map(reference => entries(document, reference)).filter(reference => reference !== undefined);
  const methods = references.map(reference => pdfNameValue(document.resolve(reference.TransformMethod)));
  const docMdp = references.filter((_reference, index) => methods[index] === 'DocMDP');
  const parameter = docMdp.length === 1 ? entries(document, docMdp[0]?.TransformParams) : undefined;
  const candidate = parameter && (document.resolve(parameter.P) ?? 2);
  const permission = candidate === 1 || candidate === 2 || candidate === 3 ? candidate : undefined;
  const legacy = methods[0];
  const rights = !bound && (legacy === 'UR3' || legacy === 'UR') && refKey(permissions?.[legacy]) === key
    && references.length === 1 && entries(document, references[0]?.TransformParams);
  const kind = referencedDocMdp && docMdp.length === 1 ? 'certification' : rights ? 'usage-rights' : bound ? 'approval' : 'unbound';
  const fieldLocks = references.flatMap((reference, index) => {
    if (methods[index] !== 'FieldMDP') return [];
    const transform = entries(document, reference.TransformParams);
    const action = pdfNameValue(document.resolve(transform?.Action));
    if (action !== 'All' && action !== 'Include' && action !== 'Exclude') return [];
    const fields = items(document, transform?.Fields).flatMap(field => {
      const name = text(document, field);
      return name === undefined ? [] : [name];
    });
    return [{ action, fields } as const];
  });
  const usageRights = rights ? {
    ...optionalField('version', pdfNameValue(document.resolve(rights.V)) ?? undefined),
    ...optionalField('message', text(document, rights.Msg)),
    permissions: Object.fromEntries(['Document','Form','Annots','Signature','EF'].flatMap(category => {
      const names = items(document, rights[category]).slice(0, 64)
        .map(item => pdfNameValue(document.resolve(item))).filter((item): item is string => typeof item === 'string');
      return names.length ? [[category, names]] : [];
    })),
  } : undefined;
  return { kind, ...(usageRights ? { usageRights } : {}), ...(kind === 'certification' && permission !== undefined ? { permission } : {}), fieldLocks };
}

export const pdfSignatureRefKey = refKey;
