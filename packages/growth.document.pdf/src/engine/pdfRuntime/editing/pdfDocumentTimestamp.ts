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
import { type as operatingSystem } from 'node:os';
import type { NetworkEnvironment } from '@mokrew/contracts/environment';
import { extractPdfSyntax } from '../document/pdfDocumentHeader.js';
import { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { applyPdfDocumentAstMutation, compilePdfDocumentAst, createPdfDocumentAst } from '../document/pdfDocumentAst.js';
import { mergePdfSignatureParts } from '../document/pdfSignatureCms.js';
import { pdfSignatureCoverage } from '../document/pdfSignatureCoverage.js';
import { locatePdfSignatureFields, pdfSignatureRefKey } from '../document/pdfSignatureDeclarations.js';
import { inspectPdfSignatures } from '../document/pdfSignatureInspection.js';
import { maxTimestampReply } from '../document/pdfSignatureTimestamp.js';
import { pdfStructureStringValue } from '../document/pdfDocumentStructureHelpers.js';
import { isPdfDict, isPdfRef, type PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { preparePdfSigningDraft, signatureDictionary } from './pdfSigningDraft.js';
import { signingTrailerEntries } from './pdfSigningPolicy.js';
import { requestPdfTimestamp } from './pdfTimestampAuthority.js';

function timestampPlan(source: Uint8Array) {
  const model = parsePdfDocumentModel(Buffer.from(source));
  const { originalBytes: bytes, catalog } = model;
  const end = /(?:^|[\r\n])startxref[\0\t\n\f\r ]+(\d+)[\0\t\n\f\r ]+%%EOF[\0\t\n\f\r ]*$/u
    .exec(bytes.toString('latin1', Math.max(0, bytes.length - 2048)));
  if (model.security.encrypted || model.xref.repairs?.length || !end || Number(end[1]) !== model.xref.revisions[0]?.startOffset) return;
  const catalogRef = model.trailer.entries.Root;
  if (!isPdfRef(catalogRef)) return;
  const syntax = extractPdfSyntax(model);
  if (syntax.pageTreeRepairs.length) return;
  const pades = syntax.effectiveVersion === '1.7' && syntax.extensions.some(({ prefix, baseVersion, level, versionMatches, revisionMatches }) =>
    baseVersion === '1.7' && versionMatches && revisionMatches &&
    (prefix === 'ESIC' && [1, 2].includes(level) || prefix === 'ADBE' && level === 8));
  const permissions = model.resolve(catalog.entries.Perms);
  const usageRights = isPdfDict(permissions) ? [permissions.entries.UR, permissions.entries.UR3].filter(value => value !== undefined) : [];
  if (usageRights.length > 1 || usageRights.some(value => !isPdfRef(value))) return;
  const usageRightsKey = pdfSignatureRefKey(usageRights[0]);
  const legacyArchive = syntax.effectiveVersion === '1.7' && usageRightsKey !== undefined;
  if (syntax.effectiveVersion !== '2.0' && !pades && !legacyArchive) return;
  let declaredExtension: ReturnType<typeof pdfDict> | undefined;
  if (legacyArchive && !pades) {
    const groups = model.resolve(catalog.entries.Extensions);
    if (catalog.entries.Extensions !== undefined && (!isPdfDict(groups) || groups.entries.ESIC !== undefined)) return;
    declaredExtension = pdfDict({ ...(isPdfDict(groups) ? groups.entries : {}), ESIC: pdfDict({ BaseVersion: pdfName('1.7'), ExtensionLevel: 1 }) });
  }
  const formRef = catalog.entries.AcroForm;
  const form = model.resolve(formRef);
  if (formRef !== undefined && (!isPdfDict(form) || form.entries.XFA != null && !legacyArchive)) return;
  const formEntries = isPdfDict(form) ? form.entries : {};
  const fields = formRef === undefined ? [] : model.resolve(formEntries.Fields);
  if (!Array.isArray(fields)) return;
  const flags = formEntries.SigFlags ?? 0;
  if (typeof flags !== 'number' || !Number.isSafeInteger(flags) || flags < 0 || flags > 0x7fffffff) return;
  const names = new Set(fields.map(field => {
    const resolved = model.resolve(field);
    return pdfStructureStringValue(model.resolve(isPdfDict(resolved) ? resolved.entries.T : undefined));
  }));
  return { model, catalogRef, formRef, formEntries, fields, flags, names, declaredExtension, usageRightsKey };
}

export function canAppendPdfDocumentTimestamp(source: Uint8Array) {
  try { return timestampPlan(source) !== undefined }
  catch { return false }
}

export async function appendPdfDocumentTimestamp(source: Uint8Array, authority: string, request: NetworkEnvironment['request'],
  version: string, signal?: AbortSignal): Promise<Uint8Array> {
  signal?.throwIfAborted();
  const plan = timestampPlan(source);
  if (!plan) throw new Error('此文档需要完整、未加密的 PDF 2.0 或已声明 PAdES 的 PDF 1.7。');
  const { model, catalogRef, formRef, formEntries, fields, flags, names, declaredExtension, usageRightsKey } = plan;
  if (usageRightsKey) {
    const signatures = await inspectPdfSignatures(model, { ...(signal !== undefined && { signal }), includeChangeScope: false, includeValidationEvidence: false });
    if (!signatures.entries.some(row => row.reference === usageRightsKey && row.kind === 'usage-rights' && row.integrity === 'valid' &&
      !row.trailingUnsignedBytes)) throw new Error('无法验证 PDF 现有 Reader 扩展签名的修订字节。');
  }
  const first = maxPdfObjectNumber(model) + 1;
  const signatureRef = pdfRef(first);
  const fieldRef = pdfRef(first + 1);
  let fieldName = 'Document timestamp';
  for (let number = 2; names.has(fieldName); number++) fieldName = 'Document timestamp ' + number;

  const objects = [
    { ref: signatureRef, value: signatureDictionary({
      Type: pdfName('DocTimeStamp'), Filter: pdfName('Adobe.PPKLite'), SubFilter: pdfName('ETSI.RFC3161'),
      Prop_Build: pdfDict({ App: pdfDict({ Name: pdfName('Mokrew.PDF'), REx: version, OS: [operatingSystem()] }) }),
      V: 0,
    }, maxTimestampReply) },
    { ref: fieldRef, value: pdfDict({ FT: pdfName('Sig'), T: fieldName, V: signatureRef }) },
  ];
  const form = pdfDict({ ...formEntries, Fields: [...fields, fieldRef], SigFlags: flags | 3 });
  const catalog: PdfDictValue['entries'] = { ...model.catalog.entries, ...(declaredExtension ? { Extensions: declaredExtension } : {}) };
  if (isPdfRef(formRef)) objects.push({ ref: formRef, value: form });
  else catalog.AcroForm = form;
  if (declaredExtension || !isPdfRef(formRef)) objects.push({ ref: catalogRef, value: pdfDict(catalog) });
  const { ID: _id, ...trailerEntries } = signingTrailerEntries(model);
  const base = createPdfDocumentAst(model, {repairPageTree:false});
  const candidate = applyPdfDocumentAstMutation(base, { objects, trailerEntries });
  const bytes: Buffer = compilePdfDocumentAst(candidate);
  const key = pdfSignatureRefKey(signatureRef);
  const draft = preparePdfSigningDraft(parsePdfDocumentModel(bytes), key, maxTimestampReply);
  const timestamp = await requestPdfTimestamp(request, authority, mergePdfSignatureParts(draft.parts), signal);
  draft.write(Buffer.from(timestamp.toSchema().toBER(false)));
  signal?.throwIfAborted();
  const reopened = parsePdfDocumentModel(bytes);
  const field = locatePdfSignatureFields(reopened).find(item => item.key === pdfSignatureRefKey(fieldRef));
  const coverage = pdfSignatureCoverage(reopened, key, draft.byteRange);
  if (!coverage || coverage.end !== bytes.length || coverage.laterRevisions !== 0
    || pdfSignatureRefKey(field?.value) !== key || !bytes.subarray(0, source.length).equals(model.originalBytes)) {
    throw new Error('无法核验保存后的 PDF 文档时间戳修订。');
  }
  return bytes;
}
