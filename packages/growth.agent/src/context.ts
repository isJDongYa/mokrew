import type { ContextOptions, HistorySummary, ImagePart, Input, Model, ModelMessage, ModelReply, ModelSelection, Session, ToolDescription, Turn, Workspace } from '@mokrew/contracts/schema';
import { resourceReferenceIds } from '@mokrew/contracts/references';
import { projectHistory } from './history-compression.js';
import type { Resources } from '@mokrew/growth.resources/resources';

const images = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp']);
const desktopShots = new Set(['computer_screenshot', 'computer_focus', 'computer_act']);

function sameModel(a: ModelSelection | undefined, b: ModelSelection): boolean {
  return a?.providerId === b.providerId && a.modelId === b.modelId;
}

export function estimate(system: string, messages: ModelMessage[], tools: ToolDescription[]): number {
  let imageCost = 0;
  const serialized = messages.map(message => {
    if (message.role === 'tool' || message.role === 'assistant' || !message.images?.length) return message;
    for (const image of message.images) {
      if (image.dimensions) {
        const { width, height } = image.dimensions;
        imageCost += 256 + 256 * Math.ceil(width / 512) * Math.ceil(height / 512);
      } else imageCost += Math.max(512, Math.ceil(image.data.length / 160));
    }
    return { ...message, images: undefined };
  });
  return Math.ceil(Buffer.byteLength(JSON.stringify({ system, messages: serialized, tools })) / 3) + imageCost;
}

export class ContextBuilder {
  constructor(readonly resources: Pick<Resources, 'get' | 'bytes'>,
    private readonly workspace?: (id: string) => Workspace) {}

  private inputMessage(session: Session, input: Input, includeImages = true): ModelMessage {
    const parts: ImagePart[] = [];
    if (includeImages) for (const id of resourceReferenceIds(input.references)) {
      const scope = { workspaceId: session.workspaceId, sessionId: session.id };
      const asset = this.resources.get(id, scope);
      if (images.has(asset.mime)) parts.push({ mime: asset.mime, data: this.resources.bytes(id, scope).toString('base64') });
    }
    return { role: 'user', text: input.prompt, images: parts.length ? parts : undefined };
  }

  private history(session: Session, turns: Turn[], select: ModelSelection, includeImages = true, missingVision = false): ModelMessage[] {
    const result: ModelMessage[] = [];
    const active = includeImages ? turns.find(turn => turn.id === session.activeTurnId) : undefined;
    const latestDesktopFrame = active?.steps.flatMap(step => step.kind === 'assistant' ? step.tools : [])
      .findLast(call => desktopShots.has(call.name) && call.result?.resources?.length);
    for (const turn of turns) {
      result.push(this.inputMessage(session, turn.input, includeImages));
      for (const item of turn.steps) {
        if (item.kind === 'supplement') {
          result.push(this.inputMessage(session, item.input, includeImages));
          continue;
        }
        if (!item.text && !item.tools.length && !item.continuation) continue;
        result.push({
          role: 'assistant', text: item.text, calls: item.tools.map(({ id, name, input }) => ({ id, name, input })),
          continuation: sameModel(turn.model, select) ? item.continuation : undefined,
        });
        const previews = new Map<string, boolean>();
        for (const call of item.tools) {
          const scope = { sessionId: session.id, workspaceId: session.workspaceId };
          const original = call.result;
          const imageUnavailable = missingVision && turn.id === session.activeTurnId
            && original?.resources?.some(id => images.has(this.resources.get(id, scope).mime));
          const resolved = imageUnavailable && original
            ? { ...original, text: original.text + '\n当前模型不支持图像，请选择具有视觉能力的模型。' } : original;
          result.push({
            role: 'tool', callId: call.id, name: call.name,
            result: resolved ?? { ok: false, text: call.state === 'uncertain' ? '操作结果不确定' : '调用在轮次结束前取消' },
          });
          if (includeImages && turn.id === session.activeTurnId) {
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
          if (visuals.length) result.push({ role: 'user', text: '本轮工具生成的图像预览。', images: visuals });
        }
      }
    }
    return result;
  }

  async build(session: Session, select: ModelSelection, model: Model, tools: ToolDescription[], signal: AbortSignal,
    summarize: (options: ContextOptions) => Promise<ModelReply>):
  Promise<{ system: string; messages: ModelMessage[]; estimate: number; inputBudget: number; outputBudget: number; summaries: HistorySummary[] }> {
    const workspace = session.workspaceId && this.workspace?.(session.workspaceId);
    const system = workspace ? session.systemPrompt + '\n\n[WORKSPACE]\n' + JSON.stringify({
      id: workspace.id, name: workspace.name, path: workspace.path ?? null, defaultCwd: workspace.path ?? null,
    }) + '\n[/WORKSPACE]' : session.systemPrompt;
    const outputBudget = model.outputLimit ?? Math.min(4096, Math.floor((model.contextWindow ?? 32768) / 4));
    const limit = (model.contextWindow ?? 32768) - outputBudget;
    if (limit < 1) throw new Error('模型上下文预算无效');
    if (model.vision === false) {
      const active = session.turns.find(turn => turn.id === session.activeTurnId);
      const scope = { workspaceId: session.workspaceId, sessionId: session.id };
      const inputs = active ? [active.input, ...active.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : [])] : [];
      if (inputs.some(input => resourceReferenceIds(input.references).some(id => images.has(this.resources.get(id, scope).mime)))) {
        throw new Error('此模型不支持图像引用，请选择有视觉能力的模型');
      }
    }
    const measure = (messages: ModelMessage[]) => estimate(system, messages, tools);
    const { messages, summaries } = await projectHistory({ session, select, signal, inputBudget: limit,
      outputLimit: Math.min(outputBudget, 1500), measure,
      render: turns => this.history(session, turns, select, model.vision !== false, model.vision === false), request: summarize });
    return { system, messages, estimate: measure(messages), inputBudget: limit, outputBudget, summaries };
  }
}
