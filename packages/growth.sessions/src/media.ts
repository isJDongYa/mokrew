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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import { fileKind } from '@mokrew/contracts/file-format';
import { errorText, optionalString, selectedModel, string } from '@mokrew/contracts/schema';
import type { GenerationJob, ImagePart, MediaBlock, MediaKind, MediaProgress, OutputBlock, ReplyBlock } from '@mokrew/contracts/schema';
import { tool, UncertainToolError } from '@mokrew/contracts/tool';
import type { ToolAvailability, ToolContext } from '@mokrew/contracts/tool';
import type { Models } from '@mokrew/growth.models/models';
import type { Sessions } from './sessions.js';

const extensions: Record<string, string> = {
  'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/webp': 'webp', 'image/avif': 'avif',
  'audio/wav': 'wav', 'audio/mpeg': 'mp3', 'audio/ogg': 'ogg', 'audio/flac': 'flac', 'audio/mp4': 'm4a', 'audio/aac': 'aac',
};
function identify(bytes: Buffer, type: MediaKind): Pick<MediaBlock, 'mime' | 'width' | 'height' | 'duration'> {
  if (type === 'image') {
    const kind = fileKind('', bytes.subarray(0, 64));
    if (kind.kind !== 'image' || !extensions[kind.mime]) throw new Error('图片格式无法识别');
    if (kind.mime === 'image/png') {
      if (bytes.length < 45 || bytes.toString('ascii', bytes.length - 8, bytes.length - 4) !== 'IEND') throw new Error('PNG 数据不完整');
      return { mime: kind.mime, width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
    }
    if (kind.mime === 'image/jpeg' && bytes.readUInt16BE(bytes.length - 2) !== 0xffd9) throw new Error('JPEG 数据不完整');
    return { mime: kind.mime };
  }
  const magic = bytes.toString('ascii', 0, 4);
  if (magic === 'RIFF' && bytes.toString('ascii', 8, 12) === 'WAVE') {
    let rate = 0;
    for (let offset = 12; offset + 8 <= bytes.length;) {
      const id = bytes.toString('ascii', offset, offset + 4);
      const size = bytes.readUInt32LE(offset + 4);
      if (offset + 8 + size > bytes.length) break;
      if (id === 'fmt ' && size >= 16) rate = bytes.readUInt32LE(offset + 16);
      if (id === 'data' && rate && size) return { mime: 'audio/wav', duration: size / rate };
      offset += 8 + size + (size % 2);
    }
    throw new Error('WAV 数据不完整');
  }
  if (bytes.length > 12) {
    if (magic === 'OggS') return { mime: 'audio/ogg' };
    if (magic === 'fLaC') return { mime: 'audio/flac' };
    if (bytes.toString('ascii', 4, 8) === 'ftyp' && /^M4A/u.test(bytes.toString('ascii', 8, 12))) return { mime: 'audio/mp4' };
    if (magic.startsWith('ID3') || (bytes.readUInt16BE() & 0xffe0) === 0xffe0) {
      return { mime: !magic.startsWith('ID3') && (bytes.readUInt16BE() & 0xfff6) === 0xfff0 ? 'audio/aac' : 'audio/mpeg' };
    }
  }
  throw new Error('音频格式无法识别');
}

export function saveBlocks(owner: Sessions, scope: { workspaceId?: string; sessionId: string }, blocks: OutputBlock[], received: MediaBlock[] = []): ReplyBlock[] {
  return blocks.map((part, index) => {
    if (part.type === 'text') return part;
    try {
      const bytes = Buffer.from(part.data, 'base64');
      if (part.type === 'image' && received.length) {
        const hash = createHash('sha256').update(bytes).digest('hex');
        const index = received.findIndex(b => owner.resources.get(b.resource, scope).file === hash);
        if (index >= 0) return itemAt(received.splice(index, 1), 0);
      }
      const info = identify(bytes, part.type);
      const filename = `${part.type}-${Date.now()}-${index + 1}.${extensions[info.mime]}`;
      const asset = owner.resources.create(filename, bytes, scope, info.mime, undefined, { mediaOrigin: 'generated', ...optionalField('duration', info.duration) });
      return { type: part.type, resource: asset.id, name: asset.name, ...info, ...optionalField('transcript', part.transcript) };
    } catch (error) {
      return { type: 'text', text: `[${part.type === 'image' ? '图片' : '音频'}未保存 · ${errorText(error)}]` };
    }
  });
}
export function mediaIds(content?: ReplyBlock[]) { return content?.flatMap(b => b.type === 'text' ? [] : [b.resource]) ?? [] }

export function installGenerationTools(owner: Sessions, models: Pick<Models, 'prepareRequest'>,
  update: (context: ToolContext, media?: MediaProgress) => void,
  rememberJob: (context: ToolContext, job: GenerationJob) => void) {
  const route = (kind: MediaKind, available?: ToolAvailability['session']) => {
    const state = owner.store.read();
    const session = state.sessions.find(s => s.id === available?.id);
    const main = session?.turns.find(t => t.id === session.activeTurnId)?.model ?? selectedModel(state, session?.model);
    const selected = state.mediaModels?.[kind] ?? main;
    if (!selected) return;
    const target = models.prepareRequest(selected);
    const caps = target.model.media;
    if (!(kind === 'image' ? caps?.imageOutput : caps?.audioOutput)) return;
    // Responses provides its own image tool for the main conversation.
    if (!state.mediaModels?.[kind] && kind === 'image' && caps?.imageApi !== 'images' && session?.permissionMode === 'full' &&
      state.providers.find(p => p.id === selected.providerId)?.protocol === 'openai-responses') return;
    return { selected, target };
  };
  for (const kind of ['image', 'audio'] as const) {
    const image = kind === 'image';
    const text = { type: 'string' };
    const description = image ? '按提示生成会话图片。需要参考图时先 image_view，再选择其资源 ID。' :
      '调用已配置的音频模型生成音频。语音合成时 prompt 只写要朗读的内容。';
    owner.toolkit.register({ ...tool(kind + '_generate', description + '成品已自动显示，请勿重复生成。', {
      prompt: text, ...(image ? { size: text, images: { type: 'array', items: text } } : { voice: text }),
    }, ['prompt'], (args, context) => {
      const current = route(kind, context.session);
      if (!current) throw new Error('未配置所需生成模型');
      const { selected, target } = current;
      const prompt = string(args.prompt, '生成内容');
      const scope = owner.toolkit.scope(context);
      const inputs: ImagePart[] = [];
      if (isList(args.images) && args.images.length) {
        if (!image || target.model.media?.imageApi === 'images' || (target.model.media?.imageInput ?? target.model.vision) === false) {
          throw new Error('当前生成接口不支持参考图');
        }
        const observed = new Set(context.session.turns.find(t => t.id === context.turnId)?.steps.flatMap(step => step.kind === 'assistant' ?
          step.tools.flatMap(t => ['image_view', 'video_watch'].includes(t.name) ? t.result?.resources ?? [] : []) : []));
        let size = 0;
        for (const item of args.images) {
          const id = string(item, '参考图 ID');
          if (!observed.has(id)) throw new Error('请先在本轮调用 image_view 或 video_watch 读取参考图');
          const asset = owner.resources.get(id, scope);
          if (!asset.mime.startsWith('image/')) throw new Error('参考图必须是图片');
          const bytes = owner.resources.bytes(id, scope);
          size += bytes.length;
          if (size > (target.model.media?.maxInputBytes ?? 14 * 1024 * 1024)) throw new Error('参考图超出大小限制，请选择更小的预览图');
          inputs.push({ mime: asset.mime, data: bytes.toString('base64') });
        }
      }
      const mediaJob = context.session.turns.find(t => t.id === context.turnId)?.steps.flatMap(s => s.kind === 'assistant' ? s.tools : [])
        .find(c => c.id === context.callId)?.mediaJob;
      const generate = { type: kind, ...optionalField('size', optionalString(args.size, '尺寸')), ...optionalField('voice', optionalString(args.voice, '音色')) };
      return { canRetry: false, execute: async () => {
        const signal = AbortSignal.any([context.signal, AbortSignal.timeout(600000)]);
        try {
          const reply = await target.request({ select: selected, signal, generate, system: '', tools: [], ...(mediaJob !== undefined && { mediaJob }),
            onMediaJob: job => rememberJob(context, job),
            messages: [{ role: 'user', text: prompt, ...(inputs.length && { images: inputs }) }],
            onMedia: progress => update(context, progress) });
          signal.throwIfAborted();
          const blocks = saveBlocks(owner, scope, reply.content ?? []);
          const ids = mediaIds(blocks);
          const ok = blocks.some(b => b.type === kind);
          return { ok, resources: ids, value: { blocks, provider: selected.providerId, model: selected.modelId },
            text: ok ? '成品已保存并显示在本轮回复中' : blocks.flatMap(b => b.type === 'text' ? [b.text] : []).join('') || reply.text || '未收到所需成品' };
        } catch (error) {
          signal.throwIfAborted();
          if (error instanceof TypeError || (error instanceof Error && 'transient' in error && error.transient)) {
            throw new UncertainToolError('生成请求已中断，结果未知。为避免重复计费未自动重试。');
          }
          throw error;
        } finally { update(context) }
      } };
    }), enabled: context => {
      try { return Boolean(route(kind, context?.session)) } catch { return false }
    } });
  }
}
