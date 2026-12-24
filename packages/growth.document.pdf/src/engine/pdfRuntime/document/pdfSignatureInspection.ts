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
import { sourceOffset } from './pdfObjectStreams.js';
import { optionalField, omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import { cmsContent } from './pdfSignatureAsn1.js';
import { createHash } from 'node:crypto';
import { ContentInfo, SignedData } from 'pkijs';
import { hasIndirectPdfSignatureMember, isPdfDocumentTimestamp } from './pdfSignatureMembers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import { parsePdfDocumentModel } from './pdfDocumentModel.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfSignatureCoverage, declaredPdfSignatureByteRange, formerPdfSignatureObjects } from './pdfSignatureCoverage.js';
import { pdfSignatureScheme, verifyPdfSignatureCms } from './pdfSignatureCms.js';
import type { PdfCmsStatus, ValidationSigners } from './pdfSignatureCms.js';
import { locatePdfSignatureFields, locatePdfSignatures, pdfSignatureRefKey, pdfSignatureRules } from './pdfSignatureDeclarations.js';
import type { PdfSignatureRules } from './pdfSignatureDeclarations.js';
import { assessPdfLongTermEvidence } from './pdfLongTermEvidence.js';
import { pdfArchiveChecks, pdfPadesMaterial, pdfPadesSignedFields } from './pdfPadesEvidence.js';
import type { ArchiveStamp, PdfPadesEvidence } from './pdfPadesEvidence.js';
import type { PdfDssNativeEvidence } from './pdfSignatureValidationStore.js';
import { readPdfValidationStore } from './pdfSignatureValidationStore.js';
import { pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { assessCertifiedPdfChangeScope } from './pdfCertificationChanges.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { derContents, detachedPdfSignatureContents } from './pdfSignatureAsn1.js';
import { verifyTimestampToken } from './pdfSignatureTimestamp.js';
import type { PdfTimestampReport, PdfTimestampValidationIdentity } from './pdfSignatureTimestamp.js';

type SignatureResult = Partial<PdfSignatureRules> & {
  reference?: string;
  name?: string;
  label?: string;
  declaredSigner?: string;
  reason?: string;
  declaredDate?: string;
  filter?: string;
  subFilter?: string;
  declaredQuality?: ReturnType<typeof declaredSignatureQuality>;
  scheme?: ReturnType<typeof pdfSignatureScheme>;
  byteRange?: number[];
  rangeStatus?: 'covered' | 'invalid';
  revision?: number;
  laterRevisions?: number;
  trailingUnsignedBytes?: boolean;
  attachedToCurrentField?: boolean;
  integrity: PdfCmsStatus | 'unsigned';
  trust?: Awaited<ReturnType<typeof verifyPdfSignatureCms>>['trust'];
  digest?: Awaited<ReturnType<typeof verifyPdfSignatureCms>>['digest'];
  certificate?: Awaited<ReturnType<typeof verifyPdfSignatureCms>>['certificate'];
  timestamp?: Awaited<ReturnType<typeof verifyPdfSignatureCms>>['timestamp'];
  validationIndexTimestamp?: PdfTimestampReport;
  pades?: PdfPadesEvidence;
  validationEvidence?: Awaited<ReturnType<typeof assessPdfLongTermEvidence>>;
  offlineVerification?:{
    time:'signature'|'document'|'validation-index'|'untrusted'|'invalid'|'missing'|'unknown';
    revocationAtProof:string; revocationNow:string;
    certificateAtInspection:'expired'|'not-yet-valid'|'within-validity'|'unknown';
  };
  changeScope?: ReturnType<typeof assessCertifiedPdfChangeScope>;
};

function declaredSignatureQuality(buildProperties: unknown) {
  const build = isPdfDict(buildProperties) ? buildProperties : undefined;
  const data = build?.entries.SigQ;
  if (!isPdfDict(data)) return;
  const { entries } = data;
  const revision = entries.R;
  if (typeof revision !== 'number' || !Number.isSafeInteger(revision) || revision < 0x1_0000 || revision > 0xffff_ffff) return;
  const name = pdfNameValue(entries.Name);
  const systems = isList(entries.OS) && entries.OS.length <= 16
    ? entries.OS.map(value => pdfStructureStringValue(value)) : [];
  return { profileVersion: revision >>> 16, checkerRevision: revision & 0xffff,
    ...(name ? { name } : {}),
    ...(systems.length && systems.every(value => value && value.length <= 100) ? { operatingSystems: systems } : {}) };
}

async function validationIndexTimestamp(token: ContentInfo, contents: Buffer, subFilter: string | undefined, roots?: readonly string[]) {
  let identity: PdfTimestampValidationIdentity | undefined;
  try {
    const der = subFilter === 'adbe.pkcs7.detached' ? detachedPdfSignatureContents(contents) : derContents(contents);
    if (!der) return { report: { status: 'invalid' } as const };
    const envelope = ContentInfo.fromBER(der);
    const cms = new SignedData({ schema: cmsContent(envelope) });
    if (cms.signerInfos.length !== 1) return { report: { status: 'invalid' } as const };
    const value = new Uint8Array(itemAt(cms.signerInfos, 0).signature.getValue());
    const report = await verifyTimestampToken(token, value, roots, undefined, signer => { identity = signer });
    return { report, identity };
  } catch { return { report: { status: 'invalid' } as const } }
}

export async function inspectPdfSignatures(
  document: PdfDocumentModel, options: { signal?: Pick<AbortSignal,'throwIfAborted'>; trustAnchors?: readonly string[]; includeValidationEvidence?: boolean;
    includeChangeScope?: boolean; evidenceNow?: Date } = {},
) {
  const bytes: Buffer = document.originalBytes;
  const rows: SignatureResult[] = [];
  const nativeEvidence: PdfDssNativeEvidence | undefined = document.catalog.entries.DSS !== undefined && options.includeValidationEvidence !== false
    ? {certificates: [], crls: [], ocsp: [], timestamps: new Map<string, ContentInfo>()} : undefined;
  const validationStore = options.includeValidationEvidence !== false ? readPdfValidationStore(document, options.signal, nativeEvidence) : undefined;
  const validation = new Map<SignatureResult,{ end: number; signers: ValidationSigners; timestamp?: NonNullable<SignatureResult['timestamp']>;
    indexTimestamp?: true; archivePrefix?: number }>();
  const certificationScopes = new Map<SignatureResult, PdfDocumentModel>();
  const revisions = new Map<number, PdfDocumentModel>();
  const getCovered = (end: number) => {
    if (end === bytes.length) return document;
    const cached = revisions.get(end);
    if (cached) return cached;
    const covered = parsePdfDocumentModel(bytes.subarray(0, end));
    revisions.set(end, covered);
    return covered;
  };
  const active = locatePdfSignatures(document).map(signature => ({ ...signature, source: document, current: true }));
  const historical = formerPdfSignatureObjects(document).flatMap(({ key, offset, end }) => {
    options.signal?.throwIfAborted();
    try {
      const source = getCovered(end);
      if (sourceOffset(source.objectSources.get(key)) !== offset) return [];
      const found = locatePdfSignatures(source).find(item => item.key === key);
      return found ? [{ ...found, source, current: false }] : [];
    } catch { return [] }
  });
  for (const { key, value, field, source, current } of [...active, ...historical]) {
    options.signal?.throwIfAborted();
    const identity = {
      ...(key ? { reference: key } : {}),
      ...(field?.name ? { name: field.name } : {}),
      ...(field?.label ? { label: field.label } : {}),
    };
    if (!value) {
      rows.push({ ...identity, integrity: field?.value == null ? 'unsigned' : 'invalid' });
      continue;
    }
    const subFilter = pdfNameValue(value.entries.SubFilter) ?? undefined;
    const type = pdfNameValue(value.entries.Type);
    const isDocumentTimestamp = isPdfDocumentTimestamp(value.entries);
    const byteRange = declaredPdfSignatureByteRange(value.entries.ByteRange);
    const declared = omitUndefined({
      ...identity, filter: pdfNameValue(value.entries.Filter) ?? undefined, subFilter, scheme: pdfSignatureScheme(subFilter),
      // ISO 32000-2 Table 255 takes the timestamp identity and time from the RFC 3161 token.
      ...(!isDocumentTimestamp && omitUndefined({
        declaredSigner: pdfStructureStringValue(value.entries.Name),
        reason: pdfStructureStringValue(value.entries.Reason),
        declaredDate: pdfStructureStringValue(value.entries.M),
      })),
      byteRange,
    });
    const structurallyValid = Boolean(!hasIndirectPdfSignatureMember(value.entries) && declared.filter && declared.subFilter
      && (value.entries.Type === undefined || type === 'Sig' || type === 'DocTimeStamp')
      && ((type === 'DocTimeStamp') === (subFilter === 'ETSI.RFC3161'))
      && (type !== 'DocTimeStamp' || value.entries.V === undefined || value.entries.V === 0));
    const coverage = pdfSignatureCoverage(source, key, byteRange, document);
    if (!key || !coverage) {
      rows.push({ ...declared, rangeStatus: 'invalid', integrity: 'invalid' });
      continue;
    }
    const signed = {
      ...declared, rangeStatus: 'covered' as const, revision: coverage.revision, laterRevisions: coverage.laterRevisions,
      trailingUnsignedBytes: coverage.trailingUnsignedBytes, attachedToCurrentField: current && field !== undefined,
    };
    let coveredDocument: PdfDocumentModel;
    try { coveredDocument = getCovered(coverage.end) }
    catch { rows.push({ ...signed, integrity: 'unverifiable' }); continue }
    const original = coveredDocument.objects.get(key)?.value;
    const originalSource = coveredDocument.objectSources.get(key);
    const openSource = source.objectSources.get(key);
    if (!isPdfDict(original) || sourceOffset(originalSource) !== sourceOffset(openSource)) {
      rows.push({ ...signed, rangeStatus: 'invalid', integrity: 'invalid' });
      continue;
    }
    const originalField = locatePdfSignatureFields(coveredDocument).find(item => pdfSignatureRefKey(item.value) === key);
    const rules = pdfSignatureRules(coveredDocument, key, original, originalField !== undefined);
    if (!structurallyValid || (type === 'DocTimeStamp' && !originalField)) {
      rows.push({ ...signed, ...rules, integrity: 'invalid' });
      continue;
    }
    const [, prefixLength, suffixStart] = coverage.byteRange;
    const signers: ValidationSigners | undefined = options.includeValidationEvidence !== false ? {} : undefined;
    const crypto = await verifyPdfSignatureCms(
      coverage.contents, [bytes.subarray(0, prefixLength), bytes.subarray(suffixStart, coverage.end)], subFilter, options.trustAnchors, signers,
      { legacyCertificates: original.entries.Cert },
    );
    options.signal?.throwIfAborted();
    const declaredQuality = crypto.integrity === 'valid' && ['1.7', '2.0'].includes(effectivePdfVersion(coveredDocument) ?? '')
      ? declaredSignatureQuality(original.entries.Prop_Build) : undefined;
    const { cadesAttributes, ...checked } = crypto;
    const row: SignatureResult = omitUndefined({ ...signed, ...rules, ...checked,
      ...(declared.scheme === 'cades' && { pades: { signedFields: pdfPadesSignedFields(original.entries,cadesAttributes) } }),
      ...(declaredQuality && { declaredQuality }),
      name: originalField?.name ?? field?.name, label: originalField?.label ?? field?.label });
    rows.push(row);
    if (options.includeChangeScope !== false && crypto.integrity === 'valid' && rules.kind === 'certification' && rules.permission)
      certificationScopes.set(row, coveredDocument);
    if (signers && crypto.integrity === 'valid' && row.kind !== 'usage-rights') {
      const hash = createHash('sha1').update(coverage.contents).digest('hex').toUpperCase();
      const index = validationStore?.vri.find(entry => entry.key === hash);
      const token = index?.timestamp && nativeEvidence?.timestamps?.get(index.timestamp.reference);
      const result = token && !index.timeConflict
        ? await validationIndexTimestamp(token, coverage.contents, subFilter, options.trustAnchors) : undefined;
      if (index?.timestamp) row.validationIndexTimestamp = result?.report ?? { status: 'invalid' };
      const useIndex = row.kind !== 'timestamp' && row.timestamp?.status !== 'trusted' && result?.report.status === 'trusted' && result.identity;
      if (useIndex) signers.timestamp = useIndex;
      validation.set(row, {
        end: coverage.end, signers, ...optionalField('timestamp', useIndex ? result.report : row.timestamp),
        ...(useIndex ? { indexTimestamp: true } : {}),
        ...(row.kind === 'timestamp' && row.timestamp?.status === 'trusted' ? { archivePrefix: prefixLength } : {}),
      });
    }
  }
  if (certificationScopes.size) {
    const timestamps = new Map<number, string>();
    const approvals = new Map<number, string>();
    const duplicate = new Set<number>();
    for (const row of rows) {
      if (!row.attachedToCurrentField || !row.reference || row.revision === undefined || row.trailingUnsignedBytes) continue;
      const evidence = row.kind === 'timestamp' && row.timestamp?.status === 'trusted' ? timestamps
        : row.kind === 'approval' && row.integrity === 'valid' ? approvals : undefined;
      if (!evidence) continue;
      if (timestamps.has(row.revision) || approvals.has(row.revision)) duplicate.add(row.revision);
      else evidence.set(row.revision, row.reference);
    }
    for (const revision of duplicate) {
      timestamps.delete(revision);
      approvals.delete(revision);
    }
    for (const [row, covered] of certificationScopes) {
      if(row.permission===undefined || row.laterRevisions===undefined || row.trailingUnsignedBytes===undefined)continue;
      row.changeScope = assessCertifiedPdfChangeScope(covered, document, row.permission, row.laterRevisions,
        row.trailingUnsignedBytes, getCovered, options.signal, timestamps, approvals);
    }
  }
  if (validation.size) {
    const documentTimestamps:ArchiveStamp[] = [];
    for (const [row,candidate] of validation) {
      if (candidate.archivePrefix === undefined || row.revision === undefined || !row.byteRange) continue;
      documentTimestamps.push({...candidate,archivePrefix:candidate.archivePrefix,revision:row.revision,suffix:itemAt(row.byteRange, 2)});
    }
    documentTimestamps.sort((a,b)=>a.end-b.end);
    const now = options.evidenceNow ?? new Date();
    const checkArchives = pdfArchiveChecks(getCovered,now,options.trustAnchors,options.signal);
    for (const [row,candidate] of validation) {
      options.signal?.throwIfAborted();
      if (nativeEvidence)
        row.validationEvidence = await assessPdfLongTermEvidence(candidate, documentTimestamps, nativeEvidence, now, options.trustAnchors);
      if (!row.pades) continue;
      row.pades.material = pdfPadesMaterial(validationStore,row.validationEvidence);
      const archives = await checkArchives(candidate,documentTimestamps);
      if (archives.length) row.pades.archives = archives;
      if (row.timestamp?.status === 'trusted' && new Date(row.timestamp.date) <= now)
        row.pades.proofTime = {source:'signature',date:row.timestamp.date};
      else if (archives[0] && new Date(archives[0].time) <= now)
        row.pades.proofTime = {source:'document',date:archives[0].time};
    }
    options.signal?.throwIfAborted();
  }
  if(options.includeValidationEvidence!==false) {
    const observed=(options.evidenceNow ?? new Date()).getTime();
    for (const row of rows) {
      if (row.integrity==='unsigned') continue;
      const evidence=row.validationEvidence && 'timeSource' in row.validationEvidence ? row.validationEvidence : undefined;
      const stamp=row.timestamp;
      const from=Date.parse(row.certificate?.validFrom ?? ''),until=Date.parse(row.certificate?.validUntil ?? '');
      row.offlineVerification={
        time:row.integrity!=='valid' ? 'unknown' : evidence?.timeSource ??
          (stamp?.status==='trusted' ? row.kind==='timestamp'?'document':'signature' : stamp?.status ?? 'missing'),
        revocationAtProof:evidence?.signature?.status ?? (row.kind==='timestamp'?evidence?.timestamp?.status:undefined) ?? 'unknown',
        revocationNow:evidence?.current?.status ?? 'unknown',
        certificateAtInspection:!Number.isFinite(from+until+observed)?'unknown':observed<from?'not-yet-valid'
          :observed>until?'expired':'within-validity',
      };
    }
  }
  return { revisions: document.xref.revisions.length, entries: rows, ...(validationStore ? { validationStore } : {}) };
}

export async function openPdfSignedRevision(document: PdfDocumentModel, reference: unknown, revision: unknown, signal?: AbortSignal) {
  if (document.security.encrypted) throw new Error('Signed revision preview requires an unencrypted PDF.');
  if (typeof reference !== 'string' || !/^\d+ \d+$/u.test(reference) ||
      typeof revision !== 'number' || !Number.isSafeInteger(revision) || revision < 1) {
    throw new TypeError('Select a signed PDF revision.');
  }
  const report = await inspectPdfSignatures(document, {...(signal !== undefined && { signal }),includeValidationEvidence:false,includeChangeScope:false});
  const signature = report.entries.find(entry => entry.reference === reference && entry.revision === revision &&
    entry.rangeStatus === 'covered' && entry.integrity === 'valid');
  if (signature?.byteRange?.length !== 4) throw new Error('The selected PDF revision could not be verified.');
  signal?.throwIfAborted();
  const end = itemAt(signature.byteRange, 2) + itemAt(signature.byteRange, 3);
  const model = end === document.originalBytes.length ? document : parsePdfDocumentModel(document.originalBytes.subarray(0,end));
  return {model,revision,end};
}
