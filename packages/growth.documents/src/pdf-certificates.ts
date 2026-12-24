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
import { setOptionalField } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import type { PdfSigningCertificate, PdfSigningEngine, StoredPdfSigningCertificate } from '@mokrew/contracts/document-engine';
import type { ManagedCredentialEnvironment } from '@mokrew/contracts/environment';
import type { Store } from '@mokrew/storage';

function publicCertificate(entry: StoredPdfSigningCertificate): PdfSigningCertificate {
  const { id, label, fingerprint, subject, issuer, validFrom, validUntil, algorithm, deleting } = entry;
  return { id, label, fingerprint, subject, issuer, validFrom, validUntil, algorithm,
    ...(deleting ? { removalPending: true as const } : {}) };
}

export class PdfCertificateRegistry {
  constructor(private readonly store: Store, private readonly vault: ManagedCredentialEnvironment) {}

  list(): PdfSigningCertificate[] {
    return (this.store.read().pdfSigningCertificates ?? []).map(publicCertificate);
  }

  async import(engine: PdfSigningEngine, pfx: Buffer, password: string, signal: AbortSignal): Promise<PdfSigningCertificate[]> {
    const details = await engine.inspectPdfSigningIdentities(pfx, password, signal);
    signal.throwIfAborted();
    const previous = this.store.read().pdfSigningCertificates ?? [];
    const known = new Set(previous.map(item => item.fingerprint));
    const created: StoredPdfSigningCertificate[] = [];
    try {
      for (const identity of details) {
        if (known.has(identity.fingerprint)) continue;
        const label = identity.subject.split('\n', 1)[0]?.replace(/^CN=/u, '').slice(0, 120) || identity.fingerprint;
        const credential = this.vault.put(pfx.toString('base64'));
        created.push({ ...identity, id: randomUUID(), label, credential });
        known.add(identity.fingerprint);
      }
      if (created.length) this.store.write(state => { (state.pdfSigningCertificates ??= []).push(...created) });
    } catch (error) {
      for (const item of created) this.vault.remove(item.credential);
      throw error;
    }
    return this.list();
  }

  rename(id: string, requested: string): PdfSigningCertificate[] {
    const label = requested.trim();
    if (!label || label.length > 120 || /[\u0000-\u001f\u007f]/u.test(label)) throw new Error('证书名称须为 1 到 120 个字符');
    this.store.write(state => {
      const entry = state.pdfSigningCertificates?.find(item => item.id === id && !item.deleting);
      if (!entry) throw new Error('签名证书已移除');
      entry.label = label;
    });
    return this.list();
  }

  remove(id: string): PdfSigningCertificate[] {
    const entry = this.store.read().pdfSigningCertificates?.find(item => item.id === id);
    if (!entry) return this.list();
    if (!entry.deleting) this.store.write(state => {
      const saved = state.pdfSigningCertificates?.find(item => item.id === id);
      if (saved) saved.deleting = true;
    });
    this.finishRemoval(entry);
    return this.list();
  }

  recover(): void {
    for (const entry of this.store.read().pdfSigningCertificates ?? []) {
      if (entry.deleting) try { this.finishRemoval(entry) } catch { /* The certificate list permits a retry. */ }
    }
  }

  private finishRemoval(entry: StoredPdfSigningCertificate): void {
    this.vault.remove(entry.credential);
    this.store.write(state => {
      setOptionalField(state, 'pdfSigningCertificates', state.pdfSigningCertificates?.filter(item => item.id !== entry.id));
    });
  }

  private identity(id: string): StoredPdfSigningCertificate {
    const entry = this.store.read().pdfSigningCertificates?.find(item => item.id === id && !item.deleting);
    if (!entry) throw new Error('请选择仍可使用的 PDF 签名证书');
    return entry;
  }

  open(id: string) {
    const entry = this.identity(id);
    let pfx: Buffer;
    try { pfx = Buffer.from(this.vault.get(entry.credential), 'base64') }
    catch { throw new Error('签名证书的加密凭据不可用，请重新导入') }
    return { pfx, fingerprint: entry.fingerprint, credential: entry.credential };
  }

  confirm(id: string, credential: string): void {
    if (this.identity(id).credential !== credential) throw new Error('所选签名证书已变更');
  }
}
