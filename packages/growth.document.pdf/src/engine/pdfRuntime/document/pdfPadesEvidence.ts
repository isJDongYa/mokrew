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
import { describePdfDate } from '../syntax/pdfDate.js';
import type { PdfCadesAttributes } from './pdfSignatureCms.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { assessPdfLongTermEvidence } from './pdfLongTermEvidence.js';
import { readPdfValidationStore } from './pdfSignatureValidationStore.js';
import type { PdfDssNativeEvidence } from './pdfSignatureValidationStore.js';

type Store = ReturnType<typeof readPdfValidationStore>;
type Candidate = Parameters<typeof assessPdfLongTermEvidence>[0];
type Assessment = Awaited<ReturnType<typeof assessPdfLongTermEvidence>>;
type Check = { role: 'signature' | 'timestamp'; status: string; subject?: string; fingerprint?: string };
export type PdfArchiveProof = {
  revision: number; end: number; excluded: [number,number]; coversThrough: number;
  time: string; previousEnds: number[]; material: string[]; issues: Check[];
};

export type PdfPadesEvidence = {
  signedFields: { issues: string[]; claimedTime?: string };
  proofTime?: { source:'document'|'signature'; date:string };
  material?: { issues: Check[] };
  archives?: PdfArchiveProof[];
};

// These are specific checks from EN 319 142-1 Table 1, not a blanket conformity
// assertion. In particular CMS integrity, local trust and revocation are independent.
export function pdfPadesSignedFields(entries:Record<string,unknown>, attrs:PdfCadesAttributes | undefined) {
  const issues:string[] = [];
  const date = describePdfDate(entries.M);
  const utc = date.state === 'valid' && date.epochMs !== undefined ? new Date(date.epochMs).toISOString() : undefined;
  if (!utc) issues.push('claimed-time');
  if (entries.Cert !== undefined) issues.push('cert-entry');
  if (!attrs) issues.push('unverified-cms');
  else {
    if (attrs.binding !== 'matched') issues.push('signing-certificate-' + attrs.binding);
    if (attrs.signedTime) issues.push('cms-signing-time');
    if (attrs.duplicate) issues.push('attribute-cardinality');
    if (entries.Reason !== undefined && (attrs.policy || attrs.commitment)) issues.push('reason-conflict');
  }
  return { issues, ...(utc && { claimedTime:utc }) };
}

function storeIssues(store:Store):Check[] {
  const role = 'signature' as const;
  if (!store) return [{role,status:'missing-dss'}];
  const issues:Check[] = [];
  if (store.malformed || store.limited) issues.push({role,status:store.limited?'limited-dss':'malformed-dss'});
  for (const key of ['certificates','crls','ocsp'] as const) {
    const shared = new Set(store.global[key].map(entry=>entry.sha256));
    if (store.vri.some(index=>index[key].some(entry=>!shared.has(entry.sha256))))
      issues.push({role,status:'unlisted-vri-' + key});
  }
  return issues;
}

function pathIssues(report:Assessment|undefined, role:Check['role']):Check[] {
  if (!report || !('timeSource' in report)) return [{role,status:report?.status ?? 'unverified'}];
  const issues:Check[] = [];
  if (report.timeSource === 'validation-index') issues.push({role,status:'index-only-time'});
  for (const part of ['signature','timestamp'] as const) {
    const result = report[part];
    if (!result || result.status === 'good') continue;
    if (!result.certificates.length) issues.push({role:part,status:result.status});
    for (const cert of result.certificates) {
      if (cert.status !== 'good') issues.push({role:part,...cert});
    }
  }
  return issues;
}

export function pdfPadesMaterial(store:Store, report:Assessment|undefined) {
  return {issues:[...storeIssues(store), ...pathIssues(report,'signature')]};
}

export type ArchiveStamp = Candidate & { revision:number; suffix:number; archivePrefix:number };
export function pdfArchiveChecks(getCovered:(end:number)=>PdfDocumentModel, observed:Date,
    roots?:readonly string[], signal?:Pick<AbortSignal,'throwIfAborted'>) {
  // Material published later must never be credited to an earlier timestamp.
  const revisions = new Map<number,{store:Store; native:PdfDssNativeEvidence; results:Map<Candidate,Assessment>}>();
  return async function check(target:Candidate, stamps:ArchiveStamp[]):Promise<PdfArchiveProof[]> {
    const proofs:PdfArchiveProof[] = [];
    const previous:ArchiveStamp[] = [];
    for (const stamp of stamps) {
      if (stamp.archivePrefix < target.end || stamp.timestamp?.status !== 'trusted') continue;
      signal?.throwIfAborted();
      let snapshot = revisions.get(stamp.end);
      if (!snapshot) {
        const native:PdfDssNativeEvidence = {certificates:[],crls:[],ocsp:[]};
        const store = readPdfValidationStore(getCovered(stamp.end),signal,native);
        snapshot = {store,native,results:new Map<Candidate, Assessment>()};
        revisions.set(stamp.end,snapshot);
      }
      const issues = storeIssues(snapshot.store);
      const preceding = [target,...previous];
      const clock = new Date(stamp.timestamp.date);
      if (clock > observed) issues.push({role:'timestamp',status:'future'});
      for (const candidate of preceding) {
        signal?.throwIfAborted();
        if (candidate.end > stamp.archivePrefix) {
          issues.push({role:'timestamp',status:'partial-coverage'});
          continue;
        }
        if (candidate.timestamp?.status === 'trusted' && new Date(candidate.timestamp.date) > clock)
          issues.push({role:'timestamp',status:'out-of-order'});
        let evidence = snapshot.results.get(candidate);
        if (!evidence) {
          evidence = await assessPdfLongTermEvidence(candidate,[...previous,stamp],snapshot.native,clock < observed ? clock : observed,roots);
          snapshot.results.set(candidate,evidence);
        }
        issues.push(...pathIssues(evidence,candidate === target?'signature':'timestamp'));
      }
      proofs.push({revision:stamp.revision,end:stamp.end,excluded:[stamp.archivePrefix,stamp.suffix],
        coversThrough:stamp.archivePrefix,time:stamp.timestamp.date,previousEnds:preceding.map(item=>item.end),
        material:Object.values(snapshot.store?.global ?? {}).flatMap(group=>group.map(item=>item.sha256)),issues});
      previous.push(stamp);
    }
    return proofs;
  };
}
