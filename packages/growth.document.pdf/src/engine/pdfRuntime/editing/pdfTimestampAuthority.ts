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
import type { NetworkEnvironment } from '@mokrew/contracts/environment';
import { createTimestampQuery, maxTimestampReply, verifyTimestampReceipt } from '../document/pdfSignatureTimestamp.js';

const badReply = () => new Error('时间戳服务未返回有效的 RFC 3161 回执。');

export async function requestPdfTimestamp(request: NetworkEnvironment['request'], endpoint: string,
  signature: Uint8Array<ArrayBuffer>, signal?: AbortSignal) {
  const url = URL.parse(endpoint);
  if (!url || url.protocol !== 'https:' || url.username || url.password || url.hash || endpoint.length > 2048)
    throw new Error('请输入有效的 HTTPS 时间戳服务地址。');
  signal?.throwIfAborted();
  const deadline = AbortSignal.timeout(20_000);
  const active = signal ? AbortSignal.any([signal, deadline]) : deadline;
  const query = createTimestampQuery(signature);

  let response: Response;
  try {
    response = await request(url.href, {
      method: 'POST', headers: { 'content-type': 'application/timestamp-query', accept: 'application/timestamp-reply' },
      body: query.bytes, redirect: 'error', credentials: 'omit', cache: 'no-store', signal: active,
    });
  } catch {
    signal?.throwIfAborted();
    throw new Error(deadline.aborted ? '时间戳服务请求超时。' : '无法连接 HTTPS 时间戳服务。');
  }
  const mediaType = response.headers.get('content-type')?.split(';', 1)[0]?.trim().toLowerCase();
  if (!response.ok || mediaType !== 'application/timestamp-reply' || !response.body
    || Number(response.headers.get('content-length')) > maxTimestampReply) {
    await response.body?.cancel().catch(() => {});
    throw badReply();
  }
  const reader = response.body.getReader();
  try {
    const bytes = new Uint8Array(maxTimestampReply);
    let offset = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (offset + value.byteLength > bytes.length) throw badReply();
      bytes.set(value, offset);
      offset += value.byteLength;
    }
    active.throwIfAborted();
    return await verifyTimestampReceipt(bytes.subarray(0, offset), signature, query.request);
  } catch (error) {
    signal?.throwIfAborted();
    if (deadline.aborted) throw new Error('时间戳服务请求超时。');
    throw error;
  } finally {
    await reader.cancel().catch(() => {});
    reader.releaseLock();
  }
}
