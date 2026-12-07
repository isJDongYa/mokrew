import type { ContextOptions, HistorySummary, ImagePart, Input, ModelMessage, ModelReply, ModelSelection, PermissionMode, PromptLanguage, Session, ToolDescription, Turn, Workspace } from '@mokrew/contracts/schema';
import { defaultPromptId, runtimeGuidanceBoundary, sessionPermissionMode } from '@mokrew/contracts/schema';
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
    private readonly guidance: Record<PromptLanguage, string>,
    private readonly workspace?: (id: string) => Workspace) {}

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
    current: { turn?: Turn; input?: Input; mode: PermissionMode }, includeImages: boolean): HistoryBlock[] {
    const result: HistoryBlock[] = [];
    const userMessage = (input: Input) => this.inputMessage(session, input, includeImages,
      input === current.input ? current.mode : undefined);
    const active = session.turns.find(turn => turn.id === session.activeTurnId);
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
          continuation: sameModel(turn.model, select) ? item.continuation : undefined,
        });
        const previews = new Map<string, boolean>();
        for (const call of item.tools) {
          const scope = { sessionId: session.id, workspaceId: session.workspaceId };
          const original = call.result;
          const imageUnavailable = !includeImages && turn === active
            && original?.resources?.some(id => images.has(this.resources.get(id, scope).mime));
          const resolved = imageUnavailable && original
            ? { ...original, text: original.text + '\n当前模型不支持图像，请选择具有视觉能力的模型。' } : original;
          messages.push({
            role: 'tool', callId: call.id, name: call.name,
            result: resolved ?? { ok: false, text: call.state === 'uncertain' ? '操作结果不确定' : '调用在轮次结束前取消' },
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
  Promise<{ system: string; messages: ModelMessage[]; estimate: number; inputBudget: number; outputBudget: number; summaries: HistorySummary[] }> {
    const workspace = session.workspaceId && this.workspace?.(session.workspaceId);
    const guidance = this.guidance[session.promptLanguage ?? 'zh-CN'];
    const workspaceBlock = workspace ? '\n\n[WORKSPACE]\n' + JSON.stringify({
      id: workspace.id, name: workspace.name, virtual: !workspace.path,
      path: workspace.path ?? null, defaultCwd: workspace.path ?? null,
    }) + '\n[/WORKSPACE]' : '';
    // The bundled prompt is stored whole, including the rules from its original version.
    const stored = session.systemPrompt ?? '';
    const hasBundledRules = session.template?.id === defaultPromptId && stored.includes(runtimeGuidanceBoundary);
    const prompt = hasBundledRules || stored.includes(guidance) ? stored : [stored, guidance].filter(Boolean).join('\n\n');
    const system = prompt + workspaceBlock;
    const active = session.turns.find(turn => turn.id === session.activeTurnId);
    const turn = active ?? session.turns.at(-1);
    const current = { turn, input: turn?.steps.findLast(step => step.kind === 'supplement')?.input ?? turn?.input,
      mode: sessionPermissionMode(session) };
    const { model } = target;
    const { inputBudget, outputBudget } = target.budget(output === undefined ? undefined : { outputTokens: output });
    if (model.vision === false) {
      const scope = { workspaceId: session.workspaceId, sessionId: session.id };
      const inputs = active ? [active.input, ...active.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : [])] : [];
      if (inputs.some(input => resourceReferenceIds(input.references).some(id => images.has(this.resources.get(id, scope).mime)))) {
        throw new Error('此模型不支持图像引用，请选择有视觉能力的模型');
      }
    }
    const blocks = this.history(session, select, current, model.vision !== false);
    const { messages, summaries } = await projectHistory({ session, select, signal, system, tools, blocks,
      inputBudget, compressionBudget: summaryTokens => target.budget({ summaryTokens }),
      outputLimit: Math.min(outputBudget, 1500), request: summarize, estimates });
    return { system, messages, estimate: Math.ceil(estimate(system, messages, tools) * estimates.conversation),
      inputBudget, outputBudget, summaries };
  }
}
