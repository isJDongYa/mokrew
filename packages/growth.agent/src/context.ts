import type { ContextOptions, HistorySummary, ImagePart, Input, ModelMessage, ModelReply, ModelSelection, PermissionMode, Session, ToolDescription, Turn } from '@mokrew/contracts/schema';
import { sessionPermissionMode } from '@mokrew/contracts/schema';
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
      const scope = { workspaceId: session.workspaceId, sessionId: session.id };
      const asset = this.resources.get(id, scope);
      if (images.has(asset.mime)) parts.push({ mime: asset.mime, data: this.resources.bytes(id, scope).toString('base64') });
    }
    const text = mode ? `${input.prompt}\n\n[CURRENT PERMISSION MODE]\n${mode}\n[/CURRENT PERMISSION MODE]` : input.prompt;
    return { role: 'user', text, images: parts.length ? parts : undefined };
  }

  private history(session: Session, select: ModelSelection,
    current: { turn?: Turn; input?: Input; mode: PermissionMode }, includeImages: boolean, imageUnavailable: () => void): HistoryBlock[] {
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
          result.push({ turn, position, priority: item.input === current.input ? 3 : priority, messages: [userMessage(item.input)] });
          continue;
        }
        const required = live && ((step === latestAssistant && item.tools.length > 0) || item.tools.some(call => call.state !== 'done'));
        const messages: ModelMessage[] = [];
        result.push({ turn, position, priority: required ? 3 : priority, messages });
        if (!item.text && !item.tools.length && !item.continuation) continue;
        messages.push({
          role: 'assistant', text: item.text, calls: item.tools.map(({ id, name, input }) => ({ id, name, input })),
          continuation: sameModel(item.continuationModel ?? turn.model, select) ? item.continuation : undefined,
        });
        const previews = new Map<string, boolean>();
        for (const call of item.tools) {
          const scope = { sessionId: session.id, workspaceId: session.workspaceId };
          const original = call.result;
          if (!includeImages && turn === active && original?.resources?.some(id => images.has(this.resources.get(id, scope).mime))) imageUnavailable();
          messages.push({
            role: 'tool', callId: call.id, name: call.name,
            result: original ?? { ok: false, failure: 'cancelled', text: call.state === 'uncertain' ? '操作结果不确定' : '调用在轮次结束前取消' },
          });
          if (includeImages && turn === active) {
            const desktop = desktopShots.has(call.name);
            if (!desktop || call === latestDesktopFrame) {
              for (const id of original?.resources ?? []) previews.set(id, desktop || previews.get(id) === true);
            }
          }
        }
        if (previews.size) {
          const scope = { sessionId: session.id, workspaceId: session.workspaceId };
          const visuals = [...previews].flatMap(([id, desktop]): ImagePart[] => {
            const image = this.resources.get(id, scope);
            if (!images.has(image.mime)) return [];
            const bytes = this.resources.bytes(id, scope);
            const dimensions = desktop && image.mime === 'image/png' && bytes.length >= 24
              ? { width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) } : undefined;
            return [{ mime: image.mime, data: bytes.toString('base64'), dimensions }];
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
    const active = session.turns.find(turn => turn.id === session.activeTurnId);
    const turn = active ?? session.turns.at(-1);
    const current = { turn, input: turn?.steps.findLast(step => step.kind === 'supplement')?.input ?? turn?.input,
      mode: sessionPermissionMode(session) };
    const { model } = target;
    const sizeOf = (messages: ModelMessage[]) => Math.ceil(estimate(system, messages, tools) * estimates.conversation);
    const requestBudget = (messages: ModelMessage[], outputTokens: number | undefined, compressionFailure?: string) => {
      const inputTokens = sizeOf(messages);
      try {
        return { estimate: inputTokens, ...target.budget({ inputTokens, outputTokens }) };
      } catch (error) {
        if (!compressionFailure || !(error instanceof DiagnosticError) || error.code !== 'context-budget') throw error;
        throw new DiagnosticError(error.code, error.message + '。摘要失败，' + compressionFailure);
      }
    };
    if (session.goalChecker && active) {
      const messages = this.history({ ...session, turns: [active] }, select, { ...current, input: undefined }, false, () => {})
        .flatMap(block => block.messages);
      return { system, messages, ...requestBudget(messages, output), summaries: [], warnings: [] };
    }
    if (model.vision === false) {
      const scope = { workspaceId: session.workspaceId, sessionId: session.id };
      const inputs = active ? [active.input, ...active.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : [])] : [];
      if (inputs.some(input => resourceReferenceIds(input.references).some(id => images.has(this.resources.get(id, scope).mime)))) {
        throw new DiagnosticError('model-configuration', '此模型不支持图像引用，请选择有视觉能力的模型');
      }
    }
    let withheldImage = false;
    const blocks = this.history(session, select, current, model.vision !== false, () => { withheldImage = true });
    const required = blocks.filter(block => block.priority === 3).flatMap(block => block.messages);
    const { inputBudget, outputBudget } = requestBudget(required, output);
    const { messages, summaries, warning } = await projectHistory({ session, select, signal, system, tools, blocks,
      inputBudget, compressionBudget: summaryTokens => target.budget({ summaryTokens }),
      outputLimit: Math.min(outputBudget, 1500), request: summarize, estimates });
    const warnings: Omit<DiagnosticNotice, 'scope'>[] = [];
    if (withheldImage) warnings.push({ code: 'tool-image-unavailable', level: 'warning', action: 'configure-model',
      message: '工具已生成图像。当前模型不支持图像，可在工具详情查看。' });
    if (warning) warnings.push({ code: 'history-compression', level: 'warning',
      message: '本轮沿用可用历史，未能完成压缩 · ' + warning });
    return { system, messages, ...requestBudget(messages, outputBudget, warning), summaries, warnings };
  }
}
