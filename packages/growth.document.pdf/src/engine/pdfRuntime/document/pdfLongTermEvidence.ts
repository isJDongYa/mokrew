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
import type { PdfDssNativeEvidence } from './pdfSignatureValidationStore.js';
import { certificateAllowsDocumentSigning } from './pdfSignatureCms.js';
import { certificateAllowsTimestamp } from './pdfSignatureTimestamp.js';
import type { ValidationSigners } from './pdfSignatureCms.js';
import type { PdfTimestampReport } from './pdfSignatureTimestamp.js';
import { platformTrustAnchors } from './pdfSignatureAsn1.js';
import { certificateEvidence } from './pdfEvidencePath.js';

type Timestamp = Extract<PdfTimestampReport, { date: string }>;
type Candidate = { end: number; signers: ValidationSigners; timestamp?: PdfTimestampReport; indexTimestamp?: true; archivePrefix?: number };
type SignatureEvidence = Awaited<ReturnType<typeof certificateEvidence>>;

const availableTime = (value: PdfTimestampReport | undefined): value is Timestamp => value?.status === 'trusted';

export async function assessPdfLongTermEvidence(candidate: Candidate, documentTimestamps: Candidate[], evidence: PdfDssNativeEvidence,
  observed: Date, trustAnchors?: readonly string[]) {
  const roots = trustAnchors ?? platformTrustAnchors() ?? [];
  const archive = documentTimestamps.find(item => item.archivePrefix !== undefined && item.archivePrefix >= candidate.end);
  const independentTime = availableTime(candidate.timestamp) ? candidate : archive;
  const stamp = independentTime?.timestamp;
  const proof = independentTime?.signers.timestamp;
  if (!availableTime(stamp) || !proof) return { status: 'missing-trusted-time' as const };
  const at = new Date(stamp.date);
  const owner = candidate.signers.signature;
  const documentEvidence = (time: Date) => {
    if (!owner) return undefined;
    if (!certificateAllowsDocumentSigning(owner.signer, true)) return { status: 'untrusted-path' as const, certificates: [] };
    return certificateEvidence(owner.signer, evidence, roots, time, observed, owner.candidates, certificateAllowsDocumentSigning);
  };
  const results = await Promise.all([
    documentEvidence(at),
    certificateEvidence(proof.signer, evidence, roots, at, observed, proof.candidates, certificateAllowsTimestamp),
    documentEvidence(observed),
  ]);
  const [signature, timestamp, current]: [SignatureEvidence | undefined, SignatureEvidence, SignatureEvidence | undefined] = results;
  const histories = [signature?.status ?? 'good', timestamp.status];
  const status = histories.includes('revoked') ? 'revoked-at-proof' : histories.every(item => item === 'good') ? 'applicable' : 'insufficient';
  const timeSource:'document'|'validation-index'|'signature' = independentTime !== candidate || candidate.archivePrefix !== undefined ? 'document'
    : candidate.indexTimestamp ? 'validation-index' : 'signature';
  return { status, time: stamp.date, timeSource,
    ...(signature ? { signature } : {}), timestamp, ...(current ? { current } : {}) };
}
