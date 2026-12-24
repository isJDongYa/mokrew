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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { UncertainToolError } from '@mokrew/contracts/tool';
import { pcmWave } from '@mokrew/contracts/mime';
import { decodeJson, obj, str, array, type Obj } from '@mokrew/contracts/json-values';
import type { ContextOptions, MediaKind, MediaOutput, OutputBlock, Model, ModelReply } from '@mokrew/contracts/schema';
import type { ProviderEndpoint } from '@mokrew/contracts/model-providers';
import { endpoint, headersFor, requestFailure } from './providers.js';

type RequestMedia = (input: string | URL | Request, init?: RequestInit) => Promise<Response>;
const maxBytes = 64 * 1024 * 1024;
async function receive(response: Response) {
  const reader = response.body?.getReader();
  if (!reader) throw new Error('媒体响应为空');
  const chunks: Uint8Array[] = [];
  let size = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.length;
    if (size > maxBytes) { await reader.cancel(); throw new Error('媒体文件超过 64 MiB') }
    chunks.push(value);
  }
  return Buffer.concat(chunks);
}

interface Pending {
  type: MediaKind;
  mime: string;
  data: string[];
  transcript?: string;
  url?: string;
  file?: string;
}
export class MediaOutputCollector {
  private blocks: ({ type: 'text'; text: string } | Pending)[] = [];
  private audio?: Pending;
  private length = 0;
  private seen = new Set<string>();
  private completed = new Set<string>();
  constructor(private provider: ProviderEndpoint, private key: string | undefined, private options: ContextOptions,
    private request: RequestMedia) {}

  text(value: string) {
    if (!value) return;
    const last = this.blocks.at(-1);
    if (last?.type === 'text') last.text += value;
    else this.blocks.push({ type: 'text', text: value });
  }
  private progress(type: MediaKind) {
    this.options.onModelProgress?.(true);
    this.options.onMedia?.({ type, phase: 'receiving' });
  }
  private addData(part: Pending, data: string) {
    this.length += data.length;
    if (this.length > maxBytes * 4 / 3 + 8) throw new Error('媒体回复超过 64 MiB');
    part.data.push(data);
  }
  completedImage(data: string, mime: string, id?: string) {
    if (id && this.completed.has(id)) return;
    if (id) this.completed.add(id);
    if (data.length <= maxBytes * 4 / 3 + 8 && data.length % 4 !== 1 && /^[a-zA-Z0-9+/]+={0,2}$/u.test(data)) {
      this.options.onImage?.({ type: 'image', data, mime });
    }
  }
  image(item: Obj, fallback = 'image/png') {
    const uri = str(obj(item.image_url).url) ?? str(item.image_url) ?? str(item.url);
    const inline = uri?.startsWith('data:') ? uri.indexOf(';base64,') : -1;
    const data = str(item.b64_json) ?? str(item.data) ?? str(item.result) ?? (uri && inline > 0 ? uri.slice(inline + 8) : undefined);
    const id = str(item.id);
    if (id && this.seen.has(id)) return;
    if (id) this.seen.add(id);
    const part: Pending = { type: 'image', mime: uri && inline > 0 ? uri.slice(5, inline) : fallback,
      data: [], ...optionalField('url', !data ? uri : undefined), ...optionalField('file', str(item.file_id)) };
    if (data) this.addData(part, data);
    this.blocks.push(part);
    this.progress('image');
    if (data) this.completedImage(data, part.mime, id);
  }
  sound(item: Obj, mime = 'audio/pcm;rate=24000') {
    const data = str(item.data);
    const transcript = str(item.transcript);
    if (!this.audio || this.audio.mime !== mime || this.blocks.at(-1) !== this.audio) {
      this.audio = { type: 'audio', data: [], mime, ...optionalField('url', str(item.url)), ...optionalField('file', str(item.file_id)) };
      this.blocks.push(this.audio);
    }
    if (data) this.addData(this.audio, data);
    if (transcript) this.audio.transcript = (this.audio.transcript ?? '') + transcript;
    this.progress('audio');
  }
  inline(item: Obj) {
    const mime = str(item.mimeType ?? item.mime_type) ?? '';
    if (mime.startsWith('image/')) this.image(item, mime);
    else if (mime.startsWith('audio/')) this.sound(item, mime);
    else throw new Error('模型返回了不支持的媒体类型');
  }
  chat(message: Obj, append: (s: string) => void) {
    if (typeof message.content === 'string') append(message.content);
    else for (const entry of array(message.content)) {
      const item = obj(entry);
      if (item.type === 'image_url' || item.type === 'image' || item.type === 'output_image') this.image(item);
      else if (item.type === 'audio' || item.type === 'output_audio') this.sound(obj(item.audio ?? item));
      else append(str(item.text) ?? '');
    }
    for (const image of array(message.images)) this.image(obj(image));
    if (message.audio) this.sound(obj(message.audio));
  }
  responses(items: Obj[], text: string) {
    if (!items.some(i => i.type === 'image_generation_call')) return;
    this.blocks = [];
    if (text && !items.some(i => i.type === 'message')) this.text(text);
    for (const [index, item] of items.entries()) {
      if (item.type === 'image_generation_call') this.image({ ...item, id: str(item.id) ?? String(index) }, 'image/' + (str(item.output_format) ?? 'png'));
      if (item.type === 'message') {
        if (typeof item.content === 'string') this.text(item.content);
        else for (const part of array(item.content)) this.text(str(obj(part).text) ?? '');
      }
    }
  }
  private async fetch(part: Pending) {
    const file = !part.url && part.file && /^[a-zA-Z0-9_-]+$/u.test(part.file);
    const base = endpoint(this.provider, '/');
    if (!file && !part.url) throw new Error('提供商没有返回媒体下载地址');
    const url = !part.url ? endpoint(this.provider, '/files/' + part.file + '/content') : new URL(part.url, base);
    if (url.username || url.password || url.origin !== base.origin) throw new Error('提供商返回的下载地址不在已配置的服务范围内');
    const signal = this.options.signal;
    for (let i = 0; ; i++) {
      try {
        const response = await this.request(url, { signal, redirect: 'error', ...(file && { headers: headersFor(this.provider, this.key, url) }) });
        if (!response.ok) throw new Error('下载失败 HTTP ' + response.status);
        const mime = response.headers.get('content-type')?.split(';')[0];
        if (mime?.startsWith(part.type + '/')) part.mime = mime;
        return await receive(response);
      } catch (error) {
        signal.throwIfAborted();
        if (i) throw error;
      }
    }
  }
  async finish(): Promise<OutputBlock[] | undefined> {
    if (!this.blocks.some(b => b.type !== 'text')) return;
    const content: OutputBlock[] = [];
    for (const part of this.blocks) {
      if (part.type === 'text') { content.push(part); continue }
      this.options.onMedia?.({ type: part.type, phase: 'saving' });
      try {
        const chunks = part.data.map(s => {
          if (!/^[a-zA-Z0-9+/]+={0,2}$/u.test(s) || s.length % 4 === 1) throw new Error('媒体编码不完整');
          return Buffer.from(s, 'base64');
        });
        let data: Buffer | undefined = chunks.length ? Buffer.concat(chunks) : part.file || part.url ? await this.fetch(part) : undefined;
        if (!data?.length) throw new Error('未收到成品数据');
        let mime = itemAt(part.mime.split(';'), 0);
        if (/^audio\/(pcm|l16|pcm16|raw)$/iu.test(mime)) {
          if (data.toString('ascii', 0, 4) !== 'RIFF') data = pcmWave(data, Number(/rate=(\d+)/u.exec(part.mime)?.[1] ?? 24000),
            Number(/channels=(\d+)/u.exec(part.mime)?.[1] ?? 1));
          mime = 'audio/wav';
        }
        const block: MediaOutput = { type: part.type, mime, data: data.toString('base64'), ...optionalField('transcript', part.transcript) };
        content.push(block);
      } catch (error) {
        this.options.signal.throwIfAborted();
        const reason = error instanceof Error && !/https?:/u.test(error.message) ? error.message : '无法取回媒体';
        content.push({ type: 'text', text: `[${part.type === 'image' ? '图片' : '音频'}未保存 · ${reason}]` });
      }
    }
    return content;
  }
}

// A 202 Location can be polled safely. Never persist a signed URL or replay the creation request.
async function generateOrResume(provider: ProviderEndpoint, key: string | undefined, url: URL, body: Obj,
  options: ContextOptions, request: RequestMedia) {
  const target = createHash('sha256').update(JSON.stringify([options.select.providerId, url.href, body.model])).digest('hex');
  const base = endpoint(provider, '/');
  const signal = options.signal;
  const location = (path: string) => {
    const job = new URL(path, url);
    if (job.origin !== url.origin || job.username || job.password || job.hash || job.search ||
      !job.pathname.startsWith(base.pathname) || !/^\/[a-z0-9_./:-]{1,512}$/iu.test(job.pathname)) {
      throw new UncertainToolError('生成任务已提交，但没有可安全查询的同源任务路径。');
    }
    return job;
  };
  let poll: URL | undefined, failures = 0;
  if (options.mediaJob) {
    if (target !== options.mediaJob.target) throw new UncertainToolError('生成模型已变化，无法查询原任务。');
    poll = location(options.mediaJob.path);
  }
  for (;;) {
    signal.throwIfAborted();
    const dest = poll ?? url;
    const headers = headersFor(provider, key, dest);
    let response: Response;
    try {
      response = await request(dest, { method: poll ? 'GET' : 'POST', headers, redirect: 'error',
        ...(!(poll) && { body: JSON.stringify(body) }), signal });
    } catch (error) {
      signal.throwIfAborted();
      if (!poll || ++failures > 2) throw error;
      await delay(1000 * failures, undefined, { signal });
      continue;
    }
    if (poll && response.status >= 500 && ++failures <= 2) {
      await response.body?.cancel();
      await delay(1000 * failures, undefined, { signal });
      continue;
    }
    if (response.status !== 202) return response;
    const path = response.headers.get('location') ?? poll?.pathname;
    await response.body?.cancel();
    if (!path) throw new UncertainToolError('服务已接受生成请求，但没有返回可查询的任务地址。');
    const next = location(path);
    if (next.href !== poll?.href) options.onMediaJob?.({ target, path: next.pathname });
    poll = next;
    const seconds = Number(response.headers.get('retry-after') ?? 2);
    await delay(Number.isFinite(seconds) ? Math.max(500, Math.min(seconds * 1000, 30000)) : 2000, undefined, { signal });
  }
}

export async function dedicatedMedia(provider: ProviderEndpoint, key: string | undefined, model: Model, options: ContextOptions,
  request: RequestMedia): Promise<ModelReply> {
  if (!options.generate) throw new Error('未指定媒体生成参数');
  const { type, voice, size } = options.generate;
  const prompt = options.messages.at(-1);
  if (prompt?.role !== 'user' || prompt.images?.length || prompt.media?.length) throw new Error('该专用接口仅支持文字输入');
  const image = type === 'image';
  const url = endpoint(provider, image ? '/images/generations' : '/audio/speech');
  const body = image ? { model: model.id, prompt: prompt.text, size, n: 1 } :
    { model: model.id, input: prompt.text, voice: voice || model.media?.voice || 'alloy', response_format: 'mp3' };
  options.onMedia?.({ type, phase: 'generating' });
  const response = await generateOrResume(provider, key, url, body, options, request);
  if (!response.ok) throw await requestFailure(response, '媒体生成请求失败', key);
  options.onMedia?.({ type, phase: 'receiving' });
  const output = new MediaOutputCollector(provider, key, options, request);
  const bytes = await receive(response);
  const contentType = response.headers.get('content-type');
  if (image && contentType?.startsWith('image/')) {
    output.image({ data: bytes.toString('base64') }, contentType);
  } else if (image) {
    const data = array(decodeJson(bytes.toString(),obj).data);
    if (!data.length) throw new UncertainToolError('提供商没有返回可保存的图片。请核对原任务结果。');
    for (const part of data) output.image(obj(part));
  }
  else output.sound({ data: bytes.toString('base64') }, contentType?.startsWith('audio/')
    ? contentType : 'audio/mpeg');
  return { text: '', calls: [], ...optionalField('content', await output.finish()) };
}
