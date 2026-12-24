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
import { editFingerprint } from './document-session.js';

type Fields = Record<string, unknown>;
type Receipt = { fingerprint: string; result: Promise<Fields>; done: boolean };

// Per-document receipts, bounded to the last 128 successful requests. Eviction
// never allows an old write through: the original revision remains mandatory.
export class WorkbookRequests {
  private readonly documents = new Map<string,Map<string,Receipt>>();

  async apply(id:string, agent:boolean, args:Fields, submit:()=>Promise<Fields>, current:()=>number) {
    const key = args.requestId;
    if (typeof key !== 'string' || !key.trim() || key.length > 128 || !Number.isSafeInteger(args.revision)
      || Number(args.revision) < 0) throw new Error('请提交工作簿 revision 和 1 至 128 字符的 requestId');
    const requests = this.documents.get(id) ?? new Map<string,Receipt>();
    this.documents.set(id,requests);
    const fingerprint = editFingerprint({
      agent, revision:args.revision, command:args.command, direction:args.direction, editOnApply:args.editOnApply,
    });
    const previous = requests.get(key);
    if (previous) {
      if (previous.fingerprint !== fingerprint) throw Object.assign(new Error('工作簿请求 requestId 已用于其他修改'),
        {code:'XLSX_REQUEST_REUSED'});
      const original = await previous.result;
      return { ...structuredClone(original), replayed:true, currentRevision:current() };
    }
    const receipt: Receipt = { fingerprint, result:submit(), done:false };
    requests.set(key,receipt);
    try {
      const response = await receipt.result;
      receipt.done = true;
      for (const [old,entry] of requests) {
        if (requests.size <= 128) break;
        if (entry.done) requests.delete(old);
      }
      return structuredClone(response);
    } catch (error) {
      if (!receipt.done) requests.delete(key);
      throw error;
    }
  }

  discard(id:string) { this.documents.delete(id) }
  clear() { this.documents.clear() }
}
