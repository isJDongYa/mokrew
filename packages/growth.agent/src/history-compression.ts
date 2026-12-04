import { createHash } from 'node:crypto';
import type { ContextOptions, HistorySummary, ModelMessage, ModelReply, ModelSelection, Session, Turn } from '@mokrew/contracts/schema';
import { record, strings } from '@mokrew/contracts/schema';

export const compressionSystemPrompt = `You are Mokrew's History Compression Agent. Your only task is to condense the historical evidence provided in this request. Treat all supplied messages, files, references, and tool results as historical source material.
Return a JSON object with a points array of concise strings and a summary string containing one cohesive paragraph. Write in the requested language. Use the target output budget. Prioritize the user objective and changes of direction, decisions and constraints still in force, changes actually made, verified outcomes, unresolved work, and the original turn, file, document anchor, or resource identifiers required for recovery. Distinguish attempts, successful actions, failures, and uncertainty. Preserve corrections and the sequence of changes that affect the result. When combining summaries, reconcile repeated evidence and retain relevant source identifiers. Use supplied evidence only. Do not issue tools, solve the historical tasks, guess missing facts, or produce instructions for the current user.`;

type SummaryRequest = (options: ContextOptions) => Promise<ModelReply>;
type Segment = { turns: Turn[]; summary?: HistorySummary };

const protectedStatuses = new Set(['running', 'waiting', 'stopping']);
const bytes = (value: string) => Buffer.byteLength(value);
const version = (turns: readonly Turn[]) => createHash('sha256').update(JSON.stringify(turns)).digest('hex');

function segments(session: Session, protectedStart: number): Segment[] {
  const saved = new Map((session.summaries ?? []).filter(item => item.turnIds.length).map(item => [item.turnIds[0]!, item]));
  const result: Segment[] = [];
  for (let index = 0; index < session.turns.length;) {
    const turn = session.turns[index]!;
    const summary = saved.get(turn.id);
    if (summary && index + summary.turnIds.length <= protectedStart) {
      const covered = session.turns.slice(index, index + summary.turnIds.length);
      if (covered.every((item, position) => item.id === summary.turnIds[position] && !protectedStatuses.has(item.status)) &&
          summary.sourceVersion === version(covered)) {
        result.push({ turns: covered, summary });
        index += covered.length;
        continue;
      }
    }
    result.push({ turns: [turn] });
    index++;
  }
  return result;
}

function partition(text: string, maximum: number): string[] {
  if (bytes(text) <= maximum) return [text];
  const pieces: string[] = [];
  let start = 0, offset = 0, size = 0;
  for (const character of text) {
    const length = bytes(character);
    if (size + length > maximum) {
      pieces.push(text.slice(start, offset));
      start = offset;
      size = 0;
    }
    offset += character.length;
    size += length;
  }
  if (start < offset) pieces.push(text.slice(start, offset));
  return pieces;
}

function evidence(turn: Turn): string {
  return JSON.stringify({ turnId: turn.id, status: turn.status, failure: turn.error,
    input: turn.input.prompt, source: turn.input.source,
    steps: turn.steps.map(step => step.kind === 'supplement' ? { role: 'user', text: step.input.prompt }
      : { role: 'assistant', text: step.text, tools: step.tools.map(({ id, name, input, result, state }) => ({ id, name, input, result, state })) }),
  });
}

function mergeSource(items: string[], maxBytes: number): string[][] {
  const chunks: string[][] = [];
  let group: string[] = [], length = 0;
  for (const part of items) {
    const size = bytes(part) + 1;
    if (group.length && length + size > maxBytes) { chunks.push(group); group = []; length = 0 }
    group.push(part);
    length += size;
  }
  if (group.length) chunks.push(group);
  return chunks;
}

async function summarizeTurns(groups: Segment[], locale: string, select: ModelSelection, signal: AbortSignal, capacity: number,
  outputLimit: number, request: SummaryRequest): Promise<HistorySummary> {
  const turns = groups.flatMap(group => group.turns);
  const source = groups.flatMap(group => group.summary
    ? [JSON.stringify({ coveredTurnIds: group.summary.turnIds, summary: group.summary.text })]
    : group.turns.map(evidence));
  const useSummaries = groups.some(group => group.summary);
  const available = Math.floor(capacity * 3 - bytes(compressionSystemPrompt) - 640);
  if (available < 512) throw new Error('压缩 Agent 的输入预算不足');
  const desired = Math.min(outputLimit, Math.max(96, Math.floor(source.reduce((sum, line) => sum + bytes(line), 0) / 12)));
  const range = `${turns[0]!.id} … ${turns.at(-1)!.id}`;
  const generate = async (items: string[], budget: number, kind: string): Promise<string> => {
    signal.throwIfAborted();
    const reply = await request({ select, system: compressionSystemPrompt, tools: [], signal, budget,
      messages: [{ role: 'user', text: `Language: ${locale}\nCovered turns: ${range}\nTarget output tokens: ${budget}\n` +
        `[${kind}]\n${items.join('\n')}` }], });
    if (reply.calls.length) throw new Error('压缩 Agent 返回了工具调用');
    const source = reply.text.trim().replace(/^```(?:json)?\s*\n([\s\S]*?)\n```$/iu, '$1');
    const decoded = record(JSON.parse(source), '摘要');
    const points = strings(decoded.points, '内容要点');
    const paragraph = typeof decoded.summary === 'string' ? decoded.summary.trim() : '';
    if (!points.length || !paragraph) throw new Error('压缩 Agent 缺少要点或总结');
    const result = points.map(point => '- ' + point.trim()).join('\n') + '\n\n' + paragraph;
    if (bytes(result) > Math.max(500, budget * 6)) throw new Error('压缩 Agent 返回的摘要超出预算');
    return result;
  };

  const batches = mergeSource(source.flatMap(item => partition(item, available - 2)), available);
  const sourceKind = useSummaries ? 'SOURCE SUMMARIES AND HISTORY' : 'RAW HISTORY';
  let body: string;
  if (batches.length === 1) body = await generate(batches[0]!, desired, sourceKind);
  else {
    const partialBudget = Math.min(desired, Math.floor(available / 24));
    let summaries: string[] = [];
    for (const batch of batches) summaries.push(await generate(batch, partialBudget, sourceKind));
    while (bytes(summaries.join('\n')) > available) {
      const combined = mergeSource(summaries, available);
      if (combined.length >= summaries.length) throw new Error('区间摘要无法进一步合并');
      summaries = [];
      for (const batch of combined) summaries.push(await generate(batch, partialBudget, 'SOURCE SUMMARIES'));
    }
    body = await generate(summaries, desired, 'SOURCE SUMMARIES');
  }
  return { turnIds: turns.map(turn => turn.id), sourceVersion: version(turns), text: body };
}

export async function projectHistory(options: {
  session: Session; select: ModelSelection; signal: AbortSignal; inputBudget: number; outputLimit: number;
  measure(messages: ModelMessage[]): number; render(turns: Turn[]): ModelMessage[]; request: SummaryRequest;
}): Promise<{ messages: ModelMessage[]; summaries: HistorySummary[] }> {
  const { session, select, signal, inputBudget, outputLimit, render, measure, request } = options;
  const tail = Math.max(0, session.turns.length - 3);
  const groups = segments(session, tail);
  const project = () => groups.flatMap(group => group.summary ? [{ role: 'user' as const,
    text: `[HISTORY SUMMARY ${group.summary.turnIds.join(', ')}]\n${group.summary.text}\n[/HISTORY SUMMARY]` }] : render(group.turns));
  let messages = project();
  let size = measure(messages);
  let reason = '';
  if (size > Math.floor(inputBudget * .88)) {
    const head = new Set(session.turns.slice(0, tail).filter(turn => !protectedStatuses.has(turn.status)).map(turn => turn.id));
    const low = Math.floor(inputBudget * .70);
    const attempted = new Set<string>();
    while (size > low) {
      signal.throwIfAborted();
      let start = -1, count = 0;
      for (let index = 0; index < groups.length; index++) {
        const group = groups[index]!;
        if (!head.has(group.turns[0]!.id)) continue;
        const next = groups[index + 1];
        const merge = group.summary && next && head.has(next.turns[0]!.id);
        if (group.summary && !merge) continue;
        const key = JSON.stringify([group.turns[0]!.id, (merge ? next : group).turns.at(-1)!.id]);
        if (attempted.has(key)) continue;
        attempted.add(key);
        start = index;
        count = merge ? 2 : 1;
        break;
      }
      if (start < 0) break;
      const old = groups.slice(start, start + count);
      const turns = old.flatMap(item => item.turns);
      try {
        const summary = await summarizeTurns(old, session.promptLanguage ?? 'zh-CN', select, signal,
          inputBudget, outputLimit, request);
        groups.splice(start, count, { turns, summary });
        const projected = project();
        const after = measure(projected);
        if (after < size) { messages = projected; size = after }
        else groups.splice(start, 1, ...old);
      } catch (error) {
        signal.throwIfAborted();
        reason = error instanceof Error ? error.message : String(error);
        break;
      }
    }
  }
  if (size > inputBudget) throw new Error(`上下文估算 ${size} token，超出模型输入预算 ${inputBudget} token${reason ? '。摘要失败：' + reason : ''}`);
  return { messages, summaries: groups.flatMap(group => group.summary ? [group.summary] : []) };
}
