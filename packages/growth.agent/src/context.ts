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
import { optionalField, isObject, isList } from '@mokrew/contracts/field-values';
import type { ContextOptions, HistorySummary, ImagePart, MediaCapabilities, MediaInput, Input, ModelMessage, ModelReply, ModelSelection, PermissionMode, Session, ToolDescription, Turn } from '@mokrew/contracts/schema';
import { defaultPromptId, sessionPermissionMode } from '@mokrew/contracts/schema';
import { DiagnosticError, diagnosticMessage } from '@mokrew/contracts/diagnostics';
import type { DiagnosticNotice } from '@mokrew/contracts/diagnostics';
import { resourceReferenceIds } from '@mokrew/contracts/references';
import { projectHistory, type HistoryBlock } from './history-compression.js';
import { estimate, type InputEstimate } from './context-size.js';
import type { Models } from '@mokrew/growth.models/models';
import type { Resources } from '@mokrew/growth.resources/resources';

export { estimate } from './context-size.js';

const images = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp']);
const desktopShots = new Set(['computer_screenshot', 'computer_focus', 'computer_act']);

function sameModel(a: ModelSelection | undefined, b: ModelSelection): boolean {
  return a?.providerId === b.providerId && a.modelId === b.modelId;
}

export class ContextBuilder {
  constructor(readonly resources: Pick<Resources, 'get' | 'bytes'>,
    private readonly renderSystemPrompt: (session: Session) => string) {}

  private inputMessage(session: Session, input: Input, includeImages: boolean, mode?: PermissionMode): ModelMessage {
    const parts: ImagePart[] = [];
    if (includeImages) for (const id of resourceReferenceIds(input.references)) {
      const scope = { ...optionalField('workspaceId', session.workspaceId), sessionId: session.id };
      const asset = this.resources.get(id, scope);
      if (!asset.mediaOrigin && images.has(asset.mime)) parts.push({ mime: asset.mime, data: this.resources.bytes(id, scope).toString('base64') });
    }
    const text = mode ? `${input.prompt}\n\n[CURRENT PERMISSION MODE]\n${mode}\n[/CURRENT PERMISSION MODE]` : input.prompt;
    return { role: 'user', text, ...(parts.length && { images: parts }) };
  }

  private history(session: Session, select: ModelSelection,
    current: { turn?: Turn; input?: Input; mode: PermissionMode }, includeImages: boolean, imageUnavailable: () => void, capabilities?: MediaCapabilities): HistoryBlock[] {
    const result: HistoryBlock[] = [];
    const active = session.turns.find(turn => turn.id === session.activeTurnId);
    const userMessage = (input: Input) => {
      if (input !== current.input) return this.inputMessage(session, input, includeImages);
      const { goal } = session;
      if (goal?.revision && active?.goalId === goal.id && goal.status === 'active' &&
        (active.goalRevisionAtStart !== goal.revision || (!input.directive && input.source.kind !== 'goal'))) {
        const label = session.promptLanguage === 'en-US' ? 'Updated session goal. This supersedes the previous goal.'
          : '会话目标已更新，请以此目标为准。';
        input = { ...input, prompt: input.prompt + '\n\n' + label + '\n' + goal.objective };
      }
      return this.inputMessage(session, input, includeImages, current.mode);
    };
    const latestDesktopFrame = active?.steps.flatMap(step => step.kind === 'assistant' ? step.tools : [])
      .findLast(call => desktopShots.has(call.name) && call.result?.resources?.length);
    for (const [index, turn] of session.turns.entries()) {
      const live = turn.status === 'running' || turn.status === 'waiting' || turn.status === 'stopping';
      const priority = live ? 2 : index >= session.turns.length - 3 ? 1 : 0;
      result.push({ turn, position: 0, priority: live || turn === current.turn ? 3 : priority, messages: [userMessage(turn.input)] });
      const latestAssistant = turn.steps.findLastIndex(step => step.kind === 'assistant');
      for (const [step, item] of turn.steps.entries()) {
        const position = step + 1;
        if (item.kind === 'supplement') {
          result.push({ turn, position, priority: live || item.input === current.input ? 3 : priority, messages: [userMessage(item.input)] });
          continue;
        }
        const required = live && ((step === latestAssistant && item.tools.length > 0) || item.tools.some(call => call.state !== 'done'));
        const messages: ModelMessage[] = [];
        result.push({ turn, position, priority: required ? 3 : priority, messages });
        if (!item.text && !item.content?.length && !item.tools.length && !item.continuation) continue;
        const refs = item.content?.flatMap(b => b.type === 'text' ? [] : [`[${b.type} resource=${b.resource} ${b.name}]`]);
        let continuation = sameModel(item.continuationModel ?? turn.model, select) ? item.continuation : undefined;
        if (refs?.length && continuation) {
          const text = refs.join('\n');
          if (isList(continuation.geminiParts)) continuation = { ...continuation,
            geminiParts: [{ text }, ...continuation.geminiParts] };
          else if (isList(continuation.responsesItems)) continuation = { ...continuation,
            responsesItems: [{ role: 'assistant', content: text }, ...continuation.responsesItems] };
        }
        messages.push({
          role: 'assistant', text: item.content?.map(part => part.type === 'text' ? part.text :
            `[${part.type} resource=${part.resource} ${part.name}]${part.transcript ?? ''}`).join('\n') || item.text, calls: item.tools.map(({ id, name, input }) => ({ id, name, input })),
          ...(continuation !== undefined && { continuation }),
        });
        const previews = new Map<string, boolean>();
        const media: MediaInput[] = [];
        let inputBytes = 0;
        const mediaLimit = capabilities?.maxInputBytes ?? 14 * 1024 * 1024;
        for (const call of item.tools) {
          const scope = { sessionId: session.id, ...optionalField('workspaceId', session.workspaceId) };
          const original = call.result;
          let note = '';
          const selectedMedia = ['audio_listen', 'video_watch', 'image_view'].includes(call.name);
          const observe = turn === active && (!selectedMedia || step === latestAssistant)
            && call.name !== 'image_generate' && call.name !== 'audio_generate';
          if (observe && !includeImages && original?.resources?.some(id => images.has(this.resources.get(id, scope).mime))) {
            imageUnavailable();
            note = '当前模型不支持图像，尚未看到图像。';
          }
          if (observe && (call.name === 'audio_listen' || call.name === 'video_watch')) {
            const previous = media.length;
            for (const id of original?.resources ?? []) {
              const asset = this.resources.get(id, scope);
              if (asset.mediaOrigin !== 'observation' || !/^(audio|video)\//u.test(asset.mime)) continue;
              const type = asset.mime.startsWith('video/') ? 'video' : 'audio';
              const sound = isObject(original?.value) && original.value.includeAudio === true;
              if (type === 'audio' ? !capabilities?.audioInput : !capabilities?.videoInput || sound && !capabilities.videoAudio) {
                note = '模型不支持该原生媒体或所选音轨，未发送。请改用独立帧、单独音轨或本地数值分析，并说明实际依据。';
                continue;
              }
              if (capabilities?.maxDuration && (asset.duration ?? 0) > capabilities.maxDuration) {
                note = '超过模型时长上限，未发送。请分段读取。';
                continue;
              }
              const bytes = this.resources.bytes(id, scope);
              if (bytes.length + inputBytes > mediaLimit) {
                note = '超过模型媒体大小上限，未发送。请分段读取。';
                continue;
              }
              inputBytes += bytes.length;
              media.push({ type, mime: asset.mime, data: bytes.toString('base64'), ...optionalField('duration', asset.duration) });
            }
            if (note) {
              for (const skipped of media.splice(previous)) inputBytes -= Buffer.byteLength(skipped.data, 'base64');
            }
          }
          if (observe && includeImages && selectedMedia && original?.resources?.length) {
            const size = original.resources.reduce((sum, id) => {
              const asset = this.resources.get(id, scope);
              return sum + (images.has(asset.mime) ? (asset.size ?? this.resources.bytes(id, scope).length) : 0);
            }, 0);
            if (inputBytes + size > mediaLimit) note = '图像总量超过模型限制，未发送。请按较小宽度或更少帧读取。';
            else inputBytes += size;
          }
          messages.push({
            role: 'tool', callId: call.id, name: call.name,
            result: original && note ? { ...original, text: original.text + '\n' + note } : original ?? { ok: false, failure: 'cancelled', text: call.state === 'uncertain' ? '操作结果不确定' : '调用在轮次结束前取消' },
          });
          if (includeImages && observe && !note) {
            const desktop = desktopShots.has(call.name);
            if (!desktop || call === latestDesktopFrame) {
              for (const id of original?.resources ?? []) previews.set(id, desktop || previews.get(id) === true);
            }
          }
        }
        if (media.length) messages.push({ role: 'user', text: '本轮工具选取的媒体片段，按调用顺序排列。', media });
        if (previews.size) {
          const scope = { sessionId: session.id, ...optionalField('workspaceId', session.workspaceId) };
          const visuals = [...previews].flatMap(([id, desktop]): ImagePart[] => {
            const image = this.resources.get(id, scope);
            if (!images.has(image.mime)) return [];
            const bytes = this.resources.bytes(id, scope);
            const dimensions = desktop && image.mime === 'image/png' && bytes.length >= 24
              ? { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) } : undefined;
            return [{ mime: image.mime, data: bytes.toString('base64'), ...(dimensions !== undefined && { dimensions }) }];
          });
          if (visuals.length) messages.push({ role: 'user', text: '本轮工具生成的图像预览。', images: visuals });
        }
      }
    }
    return result;
  }

  async build(session: Session, select: ModelSelection, target: Pick<ReturnType<Models['prepareRequest']>, 'model' | 'budget'>,
    tools: ToolDescription[], signal: AbortSignal, summarize: (options: ContextOptions) => Promise<ModelReply>,
    estimates: InputEstimate = { conversation: 1, compression: 1 }, output?: number):
  Promise<{ system: string; messages: ModelMessage[]; estimate: number; inputBudget: number; outputBudget: number; summaries: HistorySummary[];
    warnings: Omit<DiagnosticNotice, 'scope'>[] }> {
    let system: string;
    try { system = session.goalChecker ? session.systemPrompt : this.renderSystemPrompt(session) }
    catch (error) { throw new DiagnosticError('system-prompt', diagnosticMessage(error)) }
    if (!session.goalChecker && session.template?.id === defaultPromptId) {
      const available = tools.map(tool => tool.name).filter(name => /^(?:(?:internal_|external_)?(?:terminal|browser)|computer|web)_/u.test(name));
      const en = session.promptLanguage === 'en-US';
      system += (en ? '\n\nHost tools available for this request\n' : '\n\n本次请求可用的运行端工具\n')
        + (available.join(', ') || (en ? 'None' : '无'));
    }
    const active = session.turns.find(turn => turn.id === session.activeTurnId);
    const turn = active ?? session.turns.at(-1);
    const current = { ...(turn !== undefined && { turn }), ...optionalField('input', turn?.steps.findLast(step => step.kind === 'supplement')?.input ?? turn?.input),
      mode: sessionPermissionMode(session) };
    const { model } = target;
    const sizeOf = (messages: ModelMessage[]) => Math.ceil(estimate(system, messages, tools) * estimates.conversation);
    const requestBudget = (messages: ModelMessage[], outputTokens?: number) => {
      const inputTokens = sizeOf(messages);
      return { estimate: inputTokens, ...target.budget({ inputTokens, ...(outputTokens !== undefined && { outputTokens }) }) };
    };
    if (session.goalChecker && active) {
      const messages = this.history({ ...session, turns: [active] }, select, { turn: active, mode: current.mode }, false, () => {})
        .flatMap(block => block.messages);
      return { system, messages, ...requestBudget(messages, output), summaries: [], warnings: [] };
    }
    const vision = model.media?.imageInput ?? model.vision;
    if (vision === false) {
      const scope = { ...optionalField('workspaceId', session.workspaceId), sessionId: session.id };
      const inputs = active ? [active.input, ...active.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : [])] : [];
      if (inputs.some(input => resourceReferenceIds(input.references).some(id => {
        const asset = this.resources.get(id, scope);
        return !asset.mediaOrigin && images.has(asset.mime);
      }))) {
        throw new DiagnosticError('model-configuration', '此模型不支持图像引用，请选择有视觉能力的模型');
      }
    }
    let withheldImage = false;
    const blocks = this.history(session, select, current, vision !== false, () => { withheldImage = true }, model.media);
    const required = blocks.filter(block => block.priority === 3).flatMap(block => block.messages);
    const { inputBudget, outputBudget } = requestBudget(required, output);
    const { messages, summaries, warning } = await projectHistory({ session, select, signal, system, tools, blocks,
      inputBudget, outputLimit: Math.min(outputBudget, Math.max(512, Math.min(8192, Math.floor(inputBudget / 32)))),
      // The requested prose length, JSON envelope and provider thinking share different limits.
      compressionBudget: tokens => target.budget({ summaryTokens: Math.ceil(tokens * 1.25) + 32,
        adaptiveThinkingTokens: Math.min(8192, Math.max(1024, tokens)) }),
      request: summarize, estimates });
    const warnings: Omit<DiagnosticNotice, 'scope'>[] = [];
    if (withheldImage) warnings.push({ code: 'tool-image-unavailable', level: 'warning', action: 'configure-model',
      message: '工具已生成图像。当前模型不支持图像，可在工具详情查看。' });
    if (warning) warnings.push({ code: 'history-compression', level: 'info', message: warning });
    return { system, messages, ...requestBudget(messages, outputBudget), summaries, warnings };
  }
}
