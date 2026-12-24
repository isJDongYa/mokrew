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
import * as cryptography from 'node:crypto';
import { pdfPasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { pdfCertificateRequiredCode, pdfAccessPermissions } from '@mokrew/contracts/pdf-protection';
import type { PdfAccessPermission, PdfReadAccess } from '@mokrew/contracts/document-engine';
import { loadPdfRecipientMaterial } from '../editing/pdfSigningIdentity.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { parsePdfDocumentModel } from './pdfDocumentModel.js';
import { InvalidPdfPassword } from './pdfSecurity.js';
import { pdfCryptMethodForFilter } from './pdfStandardSecurity.js';
import { recipientKeyForPdf } from './pdfPublicKeyProtection.js';
import type { PdfRecipientKey } from './pdfPublicKeyProtection.js';

export class PdfPasswordRequired extends Error {
  readonly code = pdfPasswordRequiredCode;

  constructor() { super('此 PDF 需要有效的打开密码。'); }
}

export class PdfCertificateRequired extends Error {
  readonly code = pdfCertificateRequiredCode;

  constructor() { super('此 PDF 使用证书加密，需要收件人的证书和私钥。'); }
}

const environmentBonds = { requireById: (id: string) => id === 'mokrew.trait.environment.cryptography' ? cryptography : undefined };

export function loadProtectedPdfForReading(input: Uint8Array, password?: string) {
  return authenticatePdfForReading(parsePdfDocumentModel(Buffer.from(input)), password);
}

export function authenticatePdfForReading(detected: PdfDocumentModel, password?: string) {
  if (detected.trailer.entries.Encrypt === undefined) return undefined;
  if (detected.security.publicKeyHandler) throw new PdfCertificateRequired();
  const revision = detected.security.revision ?? 0;
  if (!detected.security.encrypted || detected.security.filter !== 'Standard' || ![2, 3, 4, 5, 6, 7].includes(revision)
    || revision === 7 && detected.security.version !== 6)
    throw new Error('此 PDF 使用当前无法解锁的保护方式。');
  let model: PdfDocumentModel;
  try { model = parsePdfDocumentModel(detected.originalBytes, { password: password ?? '', environmentBonds }); }
  catch (error) {
    if (error instanceof InvalidPdfPassword) throw new PdfPasswordRequired();
    throw error;
  }
  if (model.security.decryption.status !== 'authenticated') {
    if (model.security.decryption.status === 'unsupported' && model.security.decryption.reason.includes('integrity MAC'))
      throw new Error('此 PDF 带有无法验证的文档完整性保护。');
    throw new Error('此 PDF 的加密筛选器暂不支持。');
  }
  return model;
}

export async function loadCertificateProtectedPdf(input: Uint8Array, identity: {bundle: Uint8Array; password: string}) {
  return withCertificateProtectedPdf(input, identity, model => model);
}

export async function withCertificateProtectedPdf<T>(input: Uint8Array, identity: {bundle: Uint8Array; password: string},
  use: (model: PdfDocumentModel, locked: PdfDocumentModel, recipient: PdfRecipientKey) => T): Promise<T> {
  const bytes = Buffer.from(input);
  const detected = parsePdfDocumentModel(bytes);
  if (!detected.security.publicKeyHandler) throw new PdfCertificateRequired();
  const identities = await loadPdfRecipientMaterial(identity.bundle, identity.password).catch(() => { throw new PdfCertificateRequired() });
  const recipient = recipientKeyForPdf(detected, identities);
  if (!recipient) throw new PdfCertificateRequired();
  try {
    const model = parsePdfDocumentModel(bytes, { environmentBonds, recipient });
    if (model.security.decryption.status !== 'authenticated') throw new PdfCertificateRequired();
    return use(model, detected, recipient);
  } finally { recipient.fileKey.fill(0) }
}

export function summarizePdfAccess(model: PdfDocumentModel): PdfReadAccess | undefined {
  const security = model.security;
  if (!security.encrypted || security.decryption.status !== 'authenticated') return undefined;
  const revision = security.revision ?? (security.publicKeyHandler && (security.version ?? 0) >= 4 ? 3 : 0);
  const owner = security.decryption.authenticatedAs === 'owner';
  const allowsUser = (number: number) => Boolean((security.permissions ?? 0) & (1 << (number - 1)));
  const allowed = (number: number) => owner || allowsUser(number);
  const permissionBits = { print: 3, printHigh: 12, copy: 5, content: 4, annotations: 6, form: 9, assembly: 11 } as const;
  const permissions: PdfAccessPermission[] = pdfAccessPermissions.filter(permission => {
    if (revision < 3 && permission === 'printHigh') return allowsUser(3);
    if (revision < 3 && permission === 'assembly') return allowsUser(4);
    if (permission === 'form') return allowsUser(6) || revision >= 3 && allowsUser(9);
    return allowsUser(permissionBits[permission]) && (permission !== 'printHigh' || allowsUser(3));
  });
  return {
    authenticatedAs: security.decryption.authenticatedAs,
    method: security.decryption.method,
    keyLengthBits: security.decryption.keyLengthBits,
    encryptMetadata: security.encryptMetadata ?? true, permissions,
    print: allowed(3), printHigh: allowed(3) && (revision < 3 || allowed(12)),
    copy: allowed(5), assistive: allowed(5) || revision >= 3 && allowed(10), modify: allowed(4), annotate: allowed(6), form: revision < 3 ? allowed(6) : allowed(9) || allowed(6),
    assemble: revision < 3 ? allowed(4) : allowed(11),
  };
}

// The file never grants a caller access to a source. Session reference checks
// precede this policy. Field locks, operation details and signing seeds are checked at execution.
export function pdfActionPolicy(access:PdfReadAccess | undefined, mode:{
  writable:boolean; annotationsOnly:boolean; formsOnly?:boolean; reorderOnly:boolean; signed:boolean;
}) {
  const copy=access?.copy!==false;
  const writable=mode.writable && !mode.reorderOnly;
  const change=writable && !mode.annotationsOnly && !mode.formsOnly;
  return {
    source:'authorized-session-required',
    file:access?.authenticatedAs ?? 'unprotected',
    mode:mode.formsOnly?'certified-form-fill':mode.annotationsOnly?'certified-annotations':mode.reorderOnly?'reorder-only':writable?'editable':'read-only',
    actions:{
      open:true,display:true,copy,assistive:access?.assistive ?? copy,agentRead:copy,extract:copy,
      editContent:change && access?.modify!==false,
      annotate:writable && !mode.formsOnly && access?.annotate!==false,
      fill:writable && !mode.annotationsOnly && access?.form!==false,
      assemble:change && access?.assemble!==false,
      reorder:mode.writable && !mode.formsOnly && !mode.annotationsOnly && access?.assemble!==false,
      print:access?.print!==false,printHigh:access?.printHigh!==false,
      sign:!access && !mode.formsOnly && !mode.annotationsOnly && (change || mode.signed) ? 'check-target' : 'denied',
    },
  } as const;
}

// Return only public algorithm identifiers and reasons. The document model
// also contains credential material, recipient data and identifiers.
export function pdfProtectionDetails(model:PdfDocumentModel, access:PdfReadAccess,
  policy:ReturnType<typeof pdfActionPolicy>, signed:boolean) {
  const security=model.security;
  const revision=security.publicKeyHandler ? security.version : security.revision;
  const method=(filter:string|undefined)=>pdfCryptMethodForFilter(security.cryptFilters,filter,revision ?? 0);
  const reason=signed ? 'signed-document' : access.authenticatedAs==='user' ? 'owner-required'
    : policy.mode==='reorder-only' ? 'reorder-only' : 'read-only';
  const restricted:Record<string,string>={};
  const required=[
    ['copy','copy'],
    ['assistive','assistive'],
    ['agentRead','copy'],
    ['extract','copy'],
    ['editContent','modify'],
    ['annotate','annotate'],
    ['fill','form'],
    ['assemble','assemble'],
    ['reorder','assemble'],
    ['print','print'],
    ['printHigh','printHigh'],
  ] as const;
  for (const [action,permission] of required) {
    if (!policy.actions[action]) restricted[action]=access[permission] ? reason : 'file-permission';
  }
  if (policy.actions.sign==='denied') restricted.sign='protected-document';
  return {
    handler:security.publicKeyHandler?'public-key':'standard',
    version:security.version,revision:security.revision,
    permissionBits:security.permissions,
    defaults:{
      strings:method(security.stringFilter),streams:method(security.streamFilter),
      embeddedFiles:method(security.embeddedFileFilter ?? security.streamFilter),
    },
    restricted,
  };
}
