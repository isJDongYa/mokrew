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
import {createHmac,randomBytes,timingSafeEqual} from 'node:crypto';
import {pdfCertificateRequiredCode,pdfPasswordRequiredCode} from '@mokrew/contracts/pdf-protection';
import type {OpenDocument} from '@mokrew/contracts/document-engine';

const sessionKey = randomBytes(32);
const idleMs = 30*60_000;
type Recipient = OpenDocument['pdfRecipient'];

function binding(id:string,password?:string,recipient?:Recipient) {
  if(!password && !recipient) return;
  const hmac=createHmac('sha256',sessionKey);
  hmac.update(JSON.stringify([id,recipient?'certificate':'password',recipient?.password??password]));
  if(recipient) hmac.update(recipient.bundle);
  return hmac.digest();
}

function required(certificate:boolean) {
  return Object.assign(new Error(certificate?'此 PDF 需要当前收件人的证书和私钥。':'此 PDF 需要有效的打开密码。'),
    {code:certificate?pdfCertificateRequiredCode:pdfPasswordRequiredCode});
}

// Keep no password or PKCS#12 bundle in this index. Closing an idle provider
// drops its decoded tree, while the encrypted recovery record remains intact.
export class PdfLiveAccess {
  private readonly lifetime=new AbortController();
  get signal() {return this.lifetime.signal}
  get protectedSource() {return !!this.proof}
  private readonly proof:Buffer | undefined;
  private readonly certificate:boolean;
  private timer:ReturnType<typeof setTimeout> | undefined;
  constructor(private readonly id:string,password:string|undefined,recipient:Recipient,private readonly expire:()=>void) {
    this.proof=binding(id,password,recipient);
    this.certificate=!!recipient;
    this.touch();
  }
  private touch() {
    if(!this.proof) return;
    if(this.timer) clearTimeout(this.timer);
    this.timer=setTimeout(this.expire,idleMs);
    this.timer.unref();
  }
  check(password:string|undefined,recipient:Recipient,credential:()=>string|undefined) {
    if(this.proof && !this.certificate) {
      let saved:Buffer|undefined;
      try { saved=binding(this.id,credential()); } catch { /* vault entry was removed or revoked */ }
      if(!saved || !timingSafeEqual(this.proof,saved)) {
        this.expire();
        throw required(false);
      }
    }
    if(password!==undefined || recipient) {
      const supplied=binding(this.id,password,recipient);
      if((supplied || this.proof) && !(supplied && this.proof && timingSafeEqual(this.proof,supplied))) {
        throw required(this.certificate || !!recipient);
      }
    }
    this.touch();
  }
  close() {
    if(this.timer) clearTimeout(this.timer);
    this.timer=undefined;
    this.lifetime.abort();
    this.proof?.fill(0);
  }
}
