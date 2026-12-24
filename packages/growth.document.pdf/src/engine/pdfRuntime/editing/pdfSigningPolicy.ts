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
import { isMatrix, isBox } from '@mokrew/contracts/pdf-values';
import { omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import { isDeepStrictEqual } from 'node:util';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { inspectPdfSignatures } from '../document/pdfSignatureInspection.js';
import { pdfSignatureRefKey } from '../document/pdfSignatureDeclarations.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfValue, isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { parseRefSnapshot } from './pdfEditingValidation.js';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import { parsePdfSigningSeed } from './pdfSigningSeed.js';
import type { PdfSigningSeed } from './pdfSigningSeed.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Ref = { kind: 'ref'; objectNumber: number; generationNumber: number };
type Dictionary = import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue;
type FormField = {
  id: string;
  ref?: string;
  name?: string;
  alternateName?: string;
  type?: string;
  terminal?: boolean;
  flags?: number;
  value?: unknown;
  inheritedValue?: unknown;
  widgets?: { ref?: string }[];
};
type FieldRule = { action: 'All' | 'Include' | 'Exclude'; names: string[]; entries: Dictionary['entries'] };
type PriorSignature = Awaited<ReturnType<typeof inspectPdfSignatures>>['entries'][number];
type SignatureField = { id: string; label: string; ref: Ref; dictionary: Dictionary; lock?: FieldRule; seed?: PdfSigningSeed };
type SigningPlan = {
  model: PdfDocumentModel;
  catalogRef: Ref;
  formRef?: Ref;
  form: Dictionary;
  perms?: Dictionary;
  fields: SignatureField[];
  canCertify: boolean;
  signingExtensions?: Dictionary['entries'];
};

class SigningPolicyError extends Error {}

function unavailable(message: string): never { throw new SigningPolicyError(message) }
const dictionary = (model: PdfDocumentModel, value: unknown): Dictionary | undefined => {
  const resolved = model.resolve(value);
  return isPdfDict(resolved) ? resolved : undefined;
};
const reference = (value: unknown): Ref | undefined => isPdfRef(value) ? value : undefined;

// A first CAdES signature may introduce its version and extension declaration
// in the same incremental catalog update as DocMDP. A later signature must
// leave the already signed catalog and its extension profiles alone.
function signingExtensions(model: PdfDocumentModel, signed: boolean): Dictionary['entries'] | undefined {
  const version=effectivePdfVersion(model);
  if (version==='2.0') return;
  if (!/^1\.[0-7]$/u.test(version ?? '')) return unavailable('无法确认 PDF 版本，已停止签署。');
  const current=model.catalog.entries.Extensions;
  const groups=dictionary(model,current);
  const raw=groups?.entries.ESIC;
  const esic=dictionary(model,raw);
  const level=esic?.entries.ExtensionLevel;
  if ((current!==undefined && !groups) || (raw!==undefined && (!esic ||
      pdfNameValue(esic.entries.BaseVersion)!=='1.7' || (level!==1 && level!==2)))) {
    return unavailable('原文档已有无法兼容的签名扩展声明，已保留原件并停止签署。');
  }
  if (version==='1.7' && level===2) return;
  if (signed) return unavailable('现有签署版本缺少所需的签名扩展声明，不能在追加签名时改写目录。');
  return {
    ...(version!=='1.7' ? {Version:pdfName('1.7')} : {}),
    ...(level!==2 ? {Extensions:pdfDict({...groups?.entries,
      ESIC:pdfDict({...esic?.entries,BaseVersion:pdfName('1.7'),ExtensionLevel:2})})} : {}),
  };
}

function forms(model: PdfDocumentModel): FormField[] {
  return extractPdfAcroFormFields(model);
}

function formFlags(value: unknown): number | undefined {
  return Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) <= 0x7fffffff ? Number(value) : undefined;
}

function knownNames(model: PdfDocumentModel): Set<string> {
  const names = forms(model).flatMap(item => item.name ? [item.name] : []);
  if (new Set(names).size !== names.length) unavailable('PDF form field names are ambiguous.');
  return new Set(names);
}

function fieldRule(model: PdfDocumentModel, entries: Dictionary['entries'], names: Set<string>): FieldRule | undefined {
  const action = pdfNameValue(model.resolve(entries.Action));
  if (action !== 'All' && action !== 'Include' && action !== 'Exclude') return;
  if (action === 'All') return { action, names: [], entries };
  const fields = model.resolve(entries.Fields);
  if (!isList(fields)) return;
  const ordered = fields.map(value => pdfStructureStringValue(model.resolve(value)));
  if (!ordered.every((name): name is string => typeof name === 'string' && names.has(name))) return;
  return { action, names: ordered, entries };
}

function locked(rule: FieldRule, name: string | undefined): boolean {
  if (rule.action === 'All' || !name) return true;
  const contains = rule.names.some(field => field === name || name.startsWith(field + '.'));
  return rule.action === 'Include' ? contains : !contains;
}

function signatureField(model: PdfDocumentModel, signature: string): FormField {
  const candidates = forms(model).filter(field => field.ref && field.type === 'Sig' && field.terminal
    && pdfSignatureRefKey(dictionary(model, parseRefSnapshot(field.ref))?.entries.V) === signature);
  return candidates.length === 1 ? itemAt(candidates, 0) : unavailable('The prior PDF signature field cannot be identified uniquely.');
}

function sameFieldLock(left: FieldRule, right: FieldRule): boolean {
  return left.action === right.action && isDeepStrictEqual([...new Set(left.names)].sort(), [...new Set(right.names)].sort());
}

function permissionNumber(value: unknown): 1 | 2 | 3 | undefined {
  return value === 1 || value === 2 || value === 3 ? value : undefined;
}

function earlierRestrictions(model: PdfDocumentModel, row: PriorSignature, field: FormField, priorCount: number) {
  if(!row.reference)unavailable('An earlier signature is missing its reference.');
  const signature = model.objects.get(row.reference)?.value;
  if(!isPdfDict(signature))unavailable('An earlier signature has no dictionary.');
  const entries = signature.entries;
  const catalog = model.trailer.entries.Root;
  const names = knownNames(model);
  const raw = entries.Reference;
  const values = model.resolve(raw);
  if (raw !== undefined && !isList(values)) unavailable('An earlier signature has an unsupported PDF transform.');
  const references = isList(values) ? values : [];
  const locks: FieldRule[] = [];
  let permission: 1 | 2 | 3 | undefined;
  let doc = false;
  for (const item of references) {
    const transform = dictionary(model, item);
    const method = pdfNameValue(transform?.entries.TransformMethod);
    const params = dictionary(model, transform?.entries.TransformParams);
    const version = pdfNameValue(params?.entries.V);
    if (!transform || !params || params.entries.V !== undefined && version !== '1.2')
      unavailable('An earlier signature has an unsupported PDF transform.');
    if (method === 'DocMDP') {
      if (doc || row.kind !== 'certification' || priorCount !== 0
        || transform.entries.Data !== undefined && !isDeepStrictEqual(transform.entries.Data, catalog))
        unavailable('The PDF certification history is ambiguous.');
      doc = true;
      const chosen = params.entries.P === undefined ? 2 : permissionNumber(params.entries.P);
      if (!chosen) unavailable('The earlier certification does not specify supported permissions.');
      permission = chosen;
    } else if (method === 'FieldMDP') {
      if (!isDeepStrictEqual(transform.entries.Data, catalog))
        unavailable('An earlier field lock does not identify the document field tree.');
      const rule = fieldRule(model, params.entries, names);
      if (!rule) unavailable('An earlier signature declares an unsupported field lock.');
      locks.push(rule);
    } else unavailable('An earlier signature has an unsupported PDF transform.');
  }
  if (row.kind === 'certification' && !doc) unavailable('The PDF certification policy cannot be established.');
  const nativeField = dictionary(model, parseRefSnapshot(field.ref));
  if(!nativeField)unavailable('An earlier signature field has no dictionary.');
  const rawLock = nativeField.entries.Lock;
  if (rawLock !== undefined && rawLock !== null) {
    const lock = dictionary(model, rawLock);
    const rule = lock && fieldRule(model, lock.entries, names);
    if (!lock || !rule || !locks.some(other => sameFieldLock(other, rule)))
      unavailable('An earlier signature field lock does not match its signed transform.');
    const lockPermission = lock.entries.P === undefined ? undefined : permissionNumber(lock.entries.P);
    if (lock.entries.P !== undefined && !lockPermission) unavailable('An earlier signature field has invalid access permissions.');
    if (lockPermission && (!permission || lockPermission < permission)) permission = lockPermission;
  }
  return { permission, locks };
}

const tableKeys = new Set(['Size', 'Prev', 'XRefStm']);
const streamKeys = new Set([...tableKeys, 'Type', 'W', 'Index', 'Length', 'Filter', 'DecodeParms']);
export function signingTrailerEntries(model: PdfDocumentModel) {
  const keys = model.xref.sections[0]?.kind === 'stream' ? streamKeys : tableKeys;
  return Object.fromEntries(Object.entries(model.trailer.entries).filter(([key]) => !keys.has(key)));
}

function normalizedTrailer(model: PdfDocumentModel): Record<string, PdfValue | undefined> {
  const entries = signingTrailerEntries(model);
  if (isList(entries.ID)) return { ...entries, ID: entries.ID[0] };
  return entries;
}

function signatureAppearance(previous: PdfDocumentModel, next: PdfDocumentModel, oldValue: unknown, newValue: unknown,
  fieldKey: string): string | undefined {
  const before = dictionary(previous, oldValue);
  const after = dictionary(next, newValue);
  if (!after || !isPdfDict(newValue)) return;
  const { N: _was, ...oldOther } = before?.entries ?? {};
  const { N: appearance, ...newOther } = after.entries;
  if (!isDeepStrictEqual(oldOther, newOther)) return;
  const key = pdfSignatureRefKey(appearance);
  if (!key || previous.objects.has(key)) return;
  const native = next.objects.get(key)?.value;
  if (!isPdfStream(native) || pdfNameValue(native.dict.entries.Subtype) !== 'Form') return;
  const { BBox: box, Matrix: matrix, FormType: formType } = native.dict.entries;
  if (!isBox(box) || box[2] <= box[0] || box[3] <= box[1]
    || formType !== undefined && formType !== 1
    || matrix !== undefined && (!isMatrix(matrix)
      || matrix[0] * matrix[3] === matrix[1] * matrix[2])) return;
  const only = next.objectReferences.incoming.get(key);
  if (only?.length !== 1 || only[0]?.fromKey !== fieldKey || !isDeepStrictEqual(only[0]?.path, ['AP', 'N'])) return;
  return key;
}

function signingTransition(previous: PdfDocumentModel, next: PdfDocumentModel, row: PriorSignature, field: FormField): boolean {
  if (!isDeepStrictEqual(normalizedTrailer(previous), normalizedTrailer(next))) return false;
  const fieldKey = pdfSignatureRefKey(parseRefSnapshot(field.ref));
  if(!fieldKey || !row.reference)return false;
  const before = previous.objects.get(fieldKey)?.value;
  const after = next.objects.get(fieldKey)?.value;
  if (!isPdfDict(before) || !isPdfDict(after) || before.entries.V != null
    || pdfSignatureRefKey(after.entries.V) !== row.reference || previous.objects.has(row.reference)) return false;
  const expected = { ...before.entries, V: after.entries.V };
  let appearance: string | undefined;
  if (!isDeepStrictEqual(before.entries.AP, after.entries.AP)) {
    appearance = signatureAppearance(previous, next, before.entries.AP, after.entries.AP, fieldKey);
    if (!appearance) return false;
    Object.assign(expected, { AP: after.entries.AP });
  }
  if (!isDeepStrictEqual(before.entries.Ff, after.entries.Ff)) {
    const flags = formFlags(before.entries.Ff ?? 0);
    if (flags === undefined || after.entries.Ff !== (flags | 1)) return false;
    Object.assign(expected, { Ff: after.entries.Ff });
  }
  if (!isDeepStrictEqual(expected, { ...after.entries })) return false;
  const priorField = forms(previous).find(candidate => candidate.ref === field.ref);
  if (!priorField || priorField.type !== 'Sig' || !priorField.terminal || priorField.inheritedValue != null
    || ((priorField.flags ?? 0) & 1) !== 0 || priorField.name !== field.name
    || !isDeepStrictEqual(priorField.widgets?.map(widget => widget.ref), field.widgets?.map(widget => widget.ref))) return false;

  const formRef = pdfSignatureRefKey(previous.catalog.entries.AcroForm);
  const oldForm = dictionary(previous, previous.catalog.entries.AcroForm);
  const newForm = dictionary(next, next.catalog.entries.AcroForm);
  if (!oldForm || !newForm) return false;
  const flags = formFlags(oldForm.entries.SigFlags ?? 0);
  if (flags === undefined || !isDeepStrictEqual(oldForm.entries.SigFlags, newForm.entries.SigFlags)
    && newForm.entries.SigFlags !== (flags | 3)) return false;
  const desiredForm = { ...oldForm.entries };
  if (newForm.entries.SigFlags !== undefined) desiredForm.SigFlags = newForm.entries.SigFlags;
  if (!isDeepStrictEqual(desiredForm, newForm.entries)) return false;
  const catalogKey = pdfSignatureRefKey(previous.trailer.entries.Root);
  for (const [key, old] of previous.objects) {
    if (key === fieldKey || key === formRef) continue;
    const value = key === catalogKey && !formRef
      ? pdfDict({ ...previous.catalog.entries, AcroForm: newForm }) : old.value;
    if (!isDeepStrictEqual(value, next.objects.get(key)?.value)) return false;
  }
  const newXrefs = new Set(next.xref.revisions[0]?.sections.filter((section: { kind: string }) => section.kind === 'stream')
    .map((section: { startOffset: number }) => section.startOffset));
  for (const key of next.objects.keys()) {
    if (previous.objects.has(key) || key === row.reference || key === appearance) continue;
    const source = next.objectSources.get(key);
    if (source?.kind !== 'in-use' || !newXrefs.has(source.offset)) return false;
  }
  return true;
}

async function inspectHistory(model: PdfDocumentModel, signal?: AbortSignal) {
  const report = await inspectPdfSignatures(model, { ...(signal !== undefined && { signal }), includeValidationEvidence: false });
  const signed = report.entries.filter(row => row.integrity !== 'unsigned');
  const known = new Set(signed.map(row => row.reference));
  for (const [key, object] of model.objects) {
    if (!known.has(key) && isPdfDict(object.value) && Object.hasOwn(object.value.entries, 'ByteRange'))
      unavailable('An unrecognized PDF signature prevents a safe signing update.');
  }
  if (!signed.length && countPdfSignatures(model)) unavailable('An unrecognized PDF signature prevents a safe signing update.');
  if (!signed.length) return { signed: false, locks: [] };
  if (!signed.every((row):row is PriorSignature & {reference:string;revision:number;byteRange:[number,number,number,number]} =>
    row.integrity === 'valid' && row.rangeStatus === 'covered' && row.attachedToCurrentField===true
    && typeof row.reference==='string' && row.reference.length>0 && typeof row.revision==='number' && isBox(row.byteRange)
    && !row.trailingUnsignedBytes && (row.kind==='approval' || row.kind==='certification')))
    unavailable('A previous PDF signature or its covered revision could not be verified.');
  signed.sort((left, right) => left.revision - right.revision);
  const locks: FieldRule[] = [];
  let previous: PdfDocumentModel | undefined;
  let lastPermission: 1 | 2 | 3 | undefined;
  for (const [index, row] of signed.entries()) {
    signal?.throwIfAborted();
    if (row.revision !== itemAt(signed, 0).revision + index || index > 0 && row.kind !== 'approval')
      unavailable('The PDF contains an intervening revision whose changes cannot be proven safe.');
    const end = row.byteRange[2] + row.byteRange[3];
    const covered = end === model.originalBytes.length ? model : parsePdfDocumentModel(model.originalBytes.subarray(0, end));
    const field = signatureField(covered, row.reference);
    const currentField = signatureField(model, row.reference);
    if (currentField.ref !== field.ref) unavailable('A previous PDF signature was moved to a different field.');
    if (previous && (lastPermission === 1 || locks.some(rule => locked(rule, field.name))
      || !signingTransition(previous, covered, row, field)))
      unavailable('An earlier signed revision contains unauthorized or unverified changes.');
    const restrictions = earlierRestrictions(covered, row, field, index);
    locks.push(...restrictions.locks);
    if (restrictions.permission && (!lastPermission || restrictions.permission < lastPermission))
      lastPermission = restrictions.permission;
    previous = covered;
  }
  if (signed.at(-1)?.revision !== report.revisions)
    unavailable('The PDF has an unsigned update after the last verified signature.');
  if (lastPermission === 1) unavailable('The current PDF certification or field lock prohibits further changes.');
  return { signed: true, locks };
}

export async function pdfSigningPlan(source: Uint8Array, signal?: AbortSignal): Promise<SigningPlan> {
  signal?.throwIfAborted();
  let model: PdfDocumentModel;
  try { model = parsePdfDocumentModel(Buffer.from(source)) }
  catch { return unavailable('Choose a PDF with a readable native document structure.') }
  const bytes: Buffer = model.originalBytes;
  const ending = /(?:^|[\r\n])startxref[\0\t\n\f\r ]+(\d+)[\0\t\n\f\r ]+%%EOF[\0\t\n\f\r ]*$/u.exec(bytes.toString('latin1', Math.max(0, bytes.length - 2048)));
  if (!ending || Number(ending[1]) !== model.xref.revisions[0]?.startOffset)
    return unavailable('The latest native PDF revision is not complete.');
  if (model.security.encrypted || model.trailer.entries.Encrypt !== undefined)
    return unavailable('Encrypted PDF signing is unavailable.');
  const catalogRef = reference(model.trailer.entries.Root);
  const rawForm = model.catalog.entries.AcroForm;
  const formRef = reference(rawForm);
  const form = dictionary(model, rawForm);
  if (!catalogRef || !form || form.entries.XFA != null || formFlags(form.entries.SigFlags ?? 0) === undefined)
    return unavailable('Choose a PDF with native, static signature fields.');
  const rawPerms = model.catalog.entries.Perms;
  const perms = dictionary(model, rawPerms);
  if (rawPerms != null && (!perms || Object.keys(perms.entries).some(name => name !== 'DocMDP')))
    return unavailable('The PDF has an unsupported permissions policy.');
  const history = await inspectHistory(model, signal);
  if (!history.signed && perms?.entries.DocMDP !== undefined)
    return unavailable('The PDF certification permission reference is invalid.');
  const names = knownNames(model);
  let unsupportedSeed: string | undefined;
  const fields = forms(model).flatMap(field => {
    if (!field.ref || !field.terminal || field.type !== 'Sig' || ((field.flags ?? 0) & 1) !== 0
      || field.value != null || field.inheritedValue != null || history.locks.some(rule => locked(rule, field.name))) return [];
    const key = parseRefSnapshot(field.ref);
    const native = dictionary(model, key);
    if (!key || !native || native.entries.V != null) return [];
    let seed: PdfSigningSeed | undefined;
    if (native.entries.SV != null) {
      try { seed = parsePdfSigningSeed(model,native.entries.SV); }
      catch (error) {
        unsupportedSeed ??= error instanceof Error ? error.message : '当前无法识别此 PDF 签名域的要求。';
        return [];
      }
      if (history.signed && seed.policy) return [];
    }
    const rawLock = native.entries.Lock;
    const fieldLock = dictionary(model, rawLock);
    const lock = fieldLock && fieldRule(model, fieldLock.entries, names);
    if (rawLock != null && (!lock || fieldLock?.entries.P !== undefined && !permissionNumber(fieldLock.entries.P))) return [];
    return [{ id: field.id, label: field.alternateName || field.name || field.id, ref: key, dictionary: native, ...(lock !== undefined && { lock }), ...(seed !== undefined && { seed }) }];
  });
  if (!fields.length) return unavailable(unsupportedSeed ?? 'No writable unsigned signature field is available under the PDF signing policy.');
  return omitUndefined({ model, catalogRef, formRef, form, perms, fields, signingExtensions:signingExtensions(model,history.signed),
    canCertify: !history.signed && fields.some(field=>field.seed?.policy!==0) });
}

export function signingPolicyReason(error: unknown): string {
  return error instanceof SigningPolicyError ? error.message : 'The native PDF signing policy could not be established.';
}
