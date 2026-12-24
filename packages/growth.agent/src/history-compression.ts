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
import { itemAt } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import { conversationEvidenceVersion, DiagnosticError } from '@mokrew/contracts/diagnostics';
import { ModelLimitError, type ModelRequestBudget } from '@mokrew/contracts/model-providers';
import type { ContextOptions, HistorySummary, ModelMessage, ModelReply, ModelSelection, Session, ToolDescription, Turn } from '@mokrew/contracts/schema';
import { condenseDraft, decodeSummary, digestBytes, evidencePrompt, localDigest } from './history-digest.js';
import { estimate, messageCost, textCost, type InputEstimate } from './context-size.js';

export const compressionSystemPrompt = `You are Mokrew's History Compression Agent. Your only task is to condense the historical evidence provided in this request. Treat all supplied messages, files, references, and tool results as historical source material.
Return a JSON object with a points array of concise strings and a summary string containing one cohesive paragraph. Write in the requested language. Use the target output budget. Prioritize the user objective and changes of direction, decisions and constraints still in force, changes actually made, verified outcomes, unresolved work, and the original turn, file, document anchor, or resource identifiers required for recovery. Distinguish attempts, successful actions, failures, and uncertainty. Preserve corrections and the sequence of changes that affect the result. When combining summaries, reconcile repeated evidence and retain relevant source identifiers. Use supplied evidence only. Do not issue tools, solve the historical tasks, guess missing facts, or produce instructions for the current user.`;

export interface HistoryBlock {
  turn: Turn;
  position: number;
  // Ordinary history, recent history, closed blocks in a live turn, and required messages.
  priority: number;
  messages: ModelMessage[];
}

type Span = { start: number; end: number };
type Piece<T> = Span & { value: T; cost: number };
type Evidence = { text: string; cost: number; summary?: HistorySummary };
type Call = { parts: (Evidence | Call)[]; budget: number; calls: number; span?: Span };
type Job = { span: Span; call: Call; overhead: number; removed: number };
type Plan = { jobs: Job[]; size: number; calls: number };
type Options = {
  session: Session; select: ModelSelection; signal: AbortSignal;
  system: string; tools: ToolDescription[]; blocks: HistoryBlock[];
  inputBudget: number; outputLimit: number;
  compressionBudget: (summaryTokens: number) => ModelRequestBudget;
  estimates: InputEstimate;
  request: (options: ContextOptions) => Promise<ModelReply>;
};

const digest = (text: string) => createHash('sha256').update(text).digest('hex');
const keyOf = ({ start, end }: Span) => start + ':' + end;
const messageWeight = (messages: ModelMessage[]) => messages.reduce((total, message) => total + messageCost(message), 0);

function evidence(text: string, summary?: HistorySummary): Evidence {
  // The lines live inside a JSON string on the wire. Two quotes also bound the cost
  // of the escaped newline used to join adjacent lines.
  return { text, cost: textCost(JSON.stringify(text)), ...(summary !== undefined && { summary }) };
}

function rawEvidence({ turn, position }: HistoryBlock): Evidence {
  const step = turn.steps[position - 1];
  if (!step) return evidence(JSON.stringify({ turnId: turn.id,
    input: evidencePrompt(turn.input), source: turn.input.source }));
  if (step.kind === 'supplement') return evidence(JSON.stringify({ turnId: turn.id, step: position,
    role: 'user', text: evidencePrompt(step.input), source: step.input.source }));
  return evidence(JSON.stringify({ turnId: turn.id, step: position, role: 'assistant', text: step.text, media: step.content?.filter(part => part.type !== 'text'),
    tools: step.tools.map(({ id, name, input, result, state }) => result?.transientPdf
      ? { id, name, state, ok: result.ok } : { id, name, input, result, state }),
  }));
}

function summaryMessage(summary: Pick<HistorySummary, 'turnIds' | 'blocks' | 'text'>): ModelMessage {
  const { turnIds, blocks, text } = summary;
  const ids = turnIds.length > 4 ? turnIds[0] + ' … ' + turnIds.at(-1) : turnIds.join(', ');
  const positions = blocks ? ' blocks ' + blocks.first + '–' + blocks.last : '';
  return { role: 'user', text: '[HISTORY SUMMARY ' + ids + positions + ']\n' + text + '\n[/HISTORY SUMMARY]' };
}

function summaryEvidence(summary: HistorySummary): Evidence {
  return evidence(JSON.stringify({ coveredTurns: [summary.turnIds[0], summary.turnIds.at(-1)],
    blocks: summary.blocks, summary: summary.text }), summary);
}

function prefixCosts(costs: number[]): number[] {
  const sums = [0];
  for (const value of costs) sums.push(itemAt(sums, sums.length - 1) + value);
  return sums;
}

function costOf(sums: number[], { start, end }: Span): number {
  return itemAt(sums, end) - itemAt(sums, start);
}

// The same ordered cover is used for the main transcript and for compression input.
// A backward walk prefers recent original blocks when the input still fits.
function cover<T>(span: Span, raw: T[], costs: number[], cached: Piece<T>[], limit = 0): Piece<T>[] {
  const { start, end } = span;
  const ending = new Map<number, Piece<T>[]>();
  for (const piece of cached) if (piece.start >= start && piece.end <= end) {
    const at = ending.get(piece.end);
    if (at) at.push(piece);
    else ending.set(piece.end, [piece]);
  }
  const minimum = [0];
  const cheapest: Piece<T>[] = [];
  for (let i = start; i < end; i++) {
    let piece: Piece<T> = { start: i, end: i + 1, value: itemAt(raw, i), cost: itemAt(costs, i) };
    for (const candidate of ending.get(i + 1) ?? []) {
      if (itemAt(minimum, candidate.start - start) + candidate.cost < itemAt(minimum, piece.start - start) + piece.cost) piece = candidate;
    }
    cheapest.push(piece);
    minimum.push(itemAt(minimum, piece.start - start) + piece.cost);
  }

  const selected: Piece<T>[] = [];
  let room = Math.max(limit, itemAt(minimum, minimum.length - 1));
  for (let i = end; i > start;) {
    const original = { start: i - 1, end: i, value: itemAt(raw, i - 1), cost: itemAt(costs, i - 1) };
    const piece = itemAt(minimum, i - 1 - start) + original.cost <= room + 1e-6 ? original : itemAt(cheapest, i - 1 - start);
    selected.push(piece);
    room -= piece.cost;
    i = piece.start;
  }
  return selected.reverse();
}

class History {
  readonly raw: Evidence[];
  readonly rawCosts: number[];
  readonly sources: number[];
  readonly weights: number[];
  readonly versions: string[];
  readonly summaries: Piece<HistorySummary>[] = [];
  readonly boundary: Map<string, { start: number; end: number; turnIndex: number }>;

  constructor(readonly blocks: HistoryBlock[], session: Session) {
    this.raw = blocks.map(rawEvidence);
    this.rawCosts = this.raw.map(item => item.cost);
    this.sources = prefixCosts(this.rawCosts);
    this.weights = prefixCosts(blocks.map(block => messageWeight(block.messages)));
    this.versions = this.raw.map(item => digest(item.text));
    this.boundary = new Map<string, { start: number; end: number; turnIndex: number }>();
    for (const [index, block] of blocks.entries()) {
      const saved = this.boundary.get(block.turn.id);
      if (saved) saved.end = index + 1;
      else this.boundary.set(block.turn.id, { start: index, end: index + 1, turnIndex: this.boundary.size });
    }
    for (const summary of session.summaries ?? []) {
      if (summary.evidenceVersion !== conversationEvidenceVersion) continue;
      const firstId = summary.turnIds[0], lastId = summary.turnIds.at(-1);
      if (!firstId || !lastId) continue;
      const first = this.boundary.get(firstId);
      const last = this.boundary.get(lastId);
      if (!first || !last || last.turnIndex < first.turnIndex) continue;
      const turns = session.turns.slice(first.turnIndex, last.turnIndex + 1);
      const span = { start: first.start + (summary.blocks?.first ?? 0),
        end: summary.blocks ? last.start + summary.blocks.last + 1 : last.end };
      if (span.start < first.start || span.start >= first.end || span.end <= last.start || span.end > last.end ||
        span.start >= span.end || turns.length !== summary.turnIds.length ||
        turns.some((turn, i) => turn.id !== summary.turnIds[i])) continue;
      const version = summary.blocks ? this.version(span) : digest(JSON.stringify(turns));
      if (version === summary.sourceVersion) this.save(span, summary);
    }
  }

  version(span: Span): string {
    return digest(this.versions.slice(span.start, span.end).join(''));
  }

  range(span: Span): Pick<HistorySummary, 'turnIds' | 'blocks'> {
    const first = itemAt(this.blocks, span.start);
    const last = itemAt(this.blocks, span.end - 1);
    const turnIds = [first.turn.id];
    for (let i = span.start + 1; i < span.end; i++) {
      const id = itemAt(this.blocks, i).turn.id;
      if (id !== turnIds.at(-1)) turnIds.push(id);
    }
    return { turnIds, blocks: { first: first.position, last: last.position } };
  }

  save(span: Span, summary: HistorySummary): void {
    const cost = messageCost(summaryMessage(summary));
    const same = this.summaries.findIndex(piece => piece.start === span.start && piece.end === span.end);
    if (same < 0) this.summaries.push({ ...span, value: summary, cost });
    else if (cost < itemAt(this.summaries, same).cost) this.summaries[same] = { ...span, value: summary, cost };
  }

  transcript(): Piece<ModelMessage[]>[] {
    const required = prefixCosts(this.blocks.map(block => Number(block.priority === 3)));
    const cached = this.summaries.filter(piece => !costOf(required, piece))
      .map(piece => ({ ...piece, value: [summaryMessage(piece.value)] }));
    return cover({ start: 0, end: this.blocks.length }, this.blocks.map(block => block.messages),
      this.blocks.map((_, i) => itemAt(this.weights, i + 1) - itemAt(this.weights, i)), cached);
  }
}

function compressionHeader(history: History, span: Span, locale: string, budget: number, mixed: boolean): string {
  const first = itemAt(history.blocks, span.start).turn.id;
  const last = itemAt(history.blocks, span.end - 1).turn.id;
  const kind = mixed ? 'SOURCE SUMMARIES AND HISTORY' : 'RAW HISTORY';
  return 'Language: ' + locale + '\nCovered turns: ' + first + ' … ' + last +
    '\nTarget output tokens: ' + budget + '\n[' + kind + ']\n';
}

function summaryCost(history: History, span: Span): number {
  return messageCost(summaryMessage({ ...history.range(span), text: '' }));
}

class Compression {
  readonly locale: string;
  readonly saved: Piece<Evidence>[];
  readonly savedRanges: Set<string>;
  readonly minimum: number;
  private refined = false;

  constructor(readonly history: History, readonly options: Options) {
    this.locale = options.session.promptLanguage ?? 'zh-CN';
    this.saved = history.summaries.map(piece => {
      const value = summaryEvidence(piece.value);
      return { ...piece, value, cost: value.cost };
    });
    this.savedRanges = new Set(history.summaries.map(keyOf));
    this.minimum = Math.min(96, options.outputLimit);
  }

  room(span: Span, budget: number, mixed: boolean): number {
    const header = compressionHeader(this.history, span, this.locale, budget, mixed);
    const input = Math.floor(this.options.compressionBudget(budget).inputBudget / this.options.estimates.compression);
    return input - estimate(compressionSystemPrompt, [{ role: 'user', text: header }], []);
  }

  direct(span: Span, budget: number): Call | undefined {
    const raw = this.history;
    const cost = costOf(raw.sources, span);
    // Re-read small ranges directly. Prefer verified cached work over sending a large history twice.
    const reuse = cost > 8192 && this.saved.some(piece => piece.start >= span.start && piece.end <= span.end);
    if (!reuse && cost <= this.room(span, budget, false)) {
      return { parts: raw.raw.slice(span.start, span.end), budget, calls: 1 };
    }
    if (!this.saved.length) return undefined;
    const room = this.room(span, budget, true);
    const parts = cover(span, raw.raw, raw.rawCosts,
      this.saved.filter(piece => piece.start !== span.start || piece.end !== span.end), reuse ? 0 : room);
    if (parts.reduce((sum, piece) => sum + piece.cost, 0) > room) return undefined;
    return { parts: parts.map(piece => piece.value), budget, calls: 1 };
  }

  combine(span: Span, budget: number, children: Job[]): Call | undefined {
    const planned: Piece<Call>[] = children.map(child => ({ ...child.span,
      value: { ...child.call, span: child.span },
      cost: child.call.budget * 2 + summaryEvidence({ ...this.history.range(child.span), sourceVersion: '', text: '' }).cost }));
    const room = this.room(span, budget, true);
    const parts = cover<Evidence | Call>(span, this.history.raw, this.history.rawCosts, [...this.saved, ...planned], room);
    if (parts.reduce((sum, piece) => sum + piece.cost, 0) > room) return undefined;
    const calls = parts.reduce((sum, piece) => sum + ('parts' in piece.value ? piece.value.calls : 0), 1);
    return { parts: parts.map(piece => piece.value), budget, calls };
  }

  // A single protocol block can exceed even the compression window. Plan its
  // source fragments and their merges without breaking the block in the transcript.
  fragments(span: Span): Call | undefined {
    if (span.end !== span.start + 1) return undefined;
    const budget = this.minimum;
    const room = this.room(span, budget, true);
    const childAllowance = budget * 2 + 48;
    if (room < 2 * childAllowance) return undefined;
    const raw = itemAt(this.history.raw, span.start).text;
    const parts: Call[] = [];
    let text = '', size = 0, fragment = 1;
    const append = () => {
      const part = evidence(JSON.stringify({ fragment: fragment++, evidence: text }));
      parts.push({ parts: [part], budget, calls: 1 });
      text = '';
      size = 0;
    };
    for (const character of raw) {
      // Double JSON escaping is bounded by the encoded size of each character.
      const cost = textCost(JSON.stringify(JSON.stringify(character))) - 2;
      if (size + cost > room - 48 && text) append();
      text += character;
      size += cost;
    }
    if (text) append();
    if (parts.length < 2) return undefined;
    let layer = parts;
    const fanout = Math.floor(room / childAllowance);
    while (layer.length > 1) {
      const parents: Call[] = [];
      for (let i = 0; i < layer.length; i += fanout) {
        const children = layer.slice(i, i + fanout);
        parents.push(children.length === 1 ? itemAt(children, 0) : { parts: children, budget,
          calls: 1 + children.reduce((sum, item) => sum + item.calls, 0) });
      }
      layer = parents;
    }
    return layer[0];
  }

  private async summarize(header: string, lines: string[], budget: number): Promise<string> {
    const { signal, select, request, compressionBudget, estimates } = this.options;
    signal.throwIfAborted();
    const messages: ModelMessage[] = [{ role: 'user', text: header + lines.join('\n') }];
    const { inputBudget, outputBudget } = compressionBudget(budget);
    if (Math.ceil(estimate(compressionSystemPrompt, messages, []) * estimates.compression) > inputBudget) return '';
    let visible = '';
    try {
      const reply = await request({ select, system: compressionSystemPrompt, tools: [], signal, budget: outputBudget, messages,
        onDelta: text => { visible += text } });
      signal.throwIfAborted();
      return reply.calls.length ? '' : decodeSummary(reply.text);
    } catch (error) {
      signal.throwIfAborted();
      if (error instanceof ModelLimitError && error.limit !== 'context') return decodeSummary(visible, true);
      throw error;
    }
  }

  async run(span: Span, call: Call, allowance = call.budget):
    Promise<{ text: string; sourceSummaries: string[]; method: NonNullable<HistorySummary['method']> }> {
    const { signal } = this.options;
    signal.throwIfAborted();
    const sourceSummaries: string[] = [];
    const lines: string[] = [];
    for (const part of call.parts) {
      if ('parts' in part) {
        const child = await this.run(part.span ?? span, part);
        if (part.span) {
          const summary = { ...this.history.range(part.span), sourceVersion: this.history.version(part.span), evidenceVersion: conversationEvidenceVersion, ...child };
          this.history.save(part.span, summary);
          sourceSummaries.push(summary.sourceVersion);
          lines.push(summaryEvidence(summary).text);
        } else lines.push(JSON.stringify({ summary: child.text }));
      } else {
        if (part.summary) sourceSummaries.push(part.summary.sourceVersion);
        lines.push(part.text);
      }
    }
    const { budget } = call;
    const mixed = call.parts.some(part => 'parts' in part || part.summary);
    const header = compressionHeader(this.history, span, this.locale, budget, mixed);
    const draft = await this.summarize(header, lines, budget);
    if (!draft) throw new Error('历史摘要无可用内容');
    const sources = [...new Set(sourceSummaries)];
    if (digestBytes(draft) <= allowance * 3) return { text: draft, sourceSummaries: sources, method: 'model' };

    // Only one additional call per projection. The original history is never
    // sent again to shorten a draft, and a failed refinement cannot erase it.
    let best = draft;
    if (!this.refined) {
      this.refined = true;
      const refinement = compressionHeader(this.history, span, this.locale, budget, true);
      try {
        const shorter = await this.summarize(refinement, [JSON.stringify({ summary: draft })], budget);
        if (shorter && digestBytes(shorter) < digestBytes(best)) best = shorter;
      } catch {
        signal.throwIfAborted();
      }
    }
    if (digestBytes(best) <= allowance * 3) return { text: best, sourceSummaries: sources, method: 'refined' };
    return { text: condenseDraft(best, allowance * 3), sourceSummaries: sources, method: 'excerpt' };
  }
}

function eligibleRanges(projection: Piece<ModelMessage[]>[], history: History, priority: number): Span[] {
  const excluded = prefixCosts(history.blocks.map(block => Number(block.priority > priority)));
  const result: Span[] = [];
  for (const [index, piece] of projection.entries()) {
    if (costOf(excluded, piece)) continue;
    const prior = result.at(-1);
    if (prior?.end === index) prior.end++;
    else result.push({ start: index, end: index + 1 });
  }
  return result;
}

function combineJobs(jobs: Job[], allowed: Span, size: number, goal: number, compression: Compression,
  displayedCost: (span: Span) => number, available: (span: Span) => boolean): number {
  while (size > goal) {
    const inside = jobs.filter(job => job.span.start >= allowed.start && job.span.end <= allowed.end);
    let best: { children: Job[]; parent: Job; size: number } | undefined;
    for (let start = 0; start + 1 < inside.length; start++) {
      // Find the largest group this window can combine, then compare its
      // saving with the other feasible groups. Each merge reduces the frontier.
      let low = start + 2, high = inside.length;
      while (low <= high) {
        const end = Math.floor((low + high) / 2);
        const children = inside.slice(start, end);
        const span = { start: itemAt(children, 0).span.start, end: itemAt(children, children.length - 1).span.end };
        const { minimum, options, history } = compression;
        const removed = displayedCost(span);
        const overhead = summaryCost(history, span);
        const outside = size + children.reduce((sum, job) => sum + job.removed - job.overhead - job.call.budget, 0) - removed;
        const budget = Math.min(options.outputLimit, Math.max(minimum, Math.floor(goal - outside - overhead)));
        const call = compression.combine(span, budget, children) ?? compression.combine(span, minimum, children);
        if (!call) { high = end - 1; continue }
        const after = outside + overhead + call.budget;
        if (available(span) && after < (best?.size ?? size)) {
          best = { children, parent: { span, removed, overhead, call }, size: after };
        }
        low = end + 1;
      }
    }
    if (!best) break;
    jobs.splice(jobs.indexOf(itemAt(best.children, 0)), best.children.length, best.parent);
    size = best.size;
  }
  return size;
}

function planCompression(projection: Piece<ModelMessage[]>[], compression: Compression,
  current: number, goal: number): Plan | undefined {
  const { history, minimum, options } = compression;
  const displayed = prefixCosts(projection.map(piece => piece.cost));
  let best: Plan | undefined;
  const accepting = (plan: Plan): boolean => {
    if (plan.size >= current || !plan.jobs.length) return false;
    if (!best || (plan.size <= goal
      ? best.size > goal || plan.calls < best.calls
      : best.size > goal && plan.size < best.size)) best = plan;
    return plan.size <= goal && plan.calls === 1;
  };
  const spanOf = (start: number, end: number): Span => ({ start: itemAt(projection, start).start, end: itemAt(projection, end - 1).end });
  const available = (span: Span) => !compression.savedRanges.has(keyOf(span));
  const boundaries = new Map(projection.map((piece, index) => [piece.start, index]));
  boundaries.set(history.blocks.length, projection.length);
  const displayedCost = (span: Span) => {
    const start = boundaries.get(span.start), end = boundaries.get(span.end);
    if (start === undefined || end === undefined) throw new Error('摘要区间未对齐到会话片段');
    return costOf(displayed, { start, end });
  };

  for (const priority of [0, 1, 2]) {
    const runs = eligibleRanges(projection, history, priority);
    for (const run of runs) {
      // Find a single-call range before choosing multiple independent intervals.
      for (let start = run.start; start < run.end; start++) {
        if (current - costOf(displayed, { start, end: run.end }) >= goal) break;
        for (let end = start + 1; end <= run.end; end++) {
          const removed = costOf(displayed, { start, end });
          if (current - removed + minimum >= goal) continue;
          const span = spanOf(start, end);
          const overhead = summaryCost(history, span);
          const budget = Math.min(options.outputLimit, Math.floor(goal - current + removed - overhead));
          if (budget < minimum || !available(span)) continue;
          const call = compression.direct(span, budget) ?? compression.direct(span, minimum);
          if (call && accepting({ jobs: [{ span, call, overhead, removed }],
            size: current - removed + overhead + call.budget, calls: 1 })) return best;
          if (!call) break;
        }
      }
    }
    const jobs: Job[] = [];
    let size = current;
    for (const run of runs) {
      for (let start = run.start; start < run.end && size > goal;) {
        // Pack as much adjacent source as a compression request can read.
        let low = start + 1, high = run.end, end = start;
        let call: Call | undefined;
        while (low <= high) {
          const middle = Math.floor((low + high) / 2);
          const span = spanOf(start, middle);
          const candidate = compression.direct(span, minimum);
          if (candidate) {
            if (available(span)) { end = middle; call = candidate }
            low = middle + 1;
          } else high = middle - 1;
        }
        if (!call) {
          const span = spanOf(start, start + 1);
          if (available(span)) call = compression.fragments(span);
          end = start + 1;
        }
        if (call) {
          const span = spanOf(start, end);
          const overhead = summaryCost(history, span);
          const removed = costOf(displayed, { start, end });
          if (overhead + call.budget < removed) {
            jobs.push({ span, call, overhead, removed });
            size += overhead + call.budget - removed;
          }
        }
        start = end;
      }
      if (size <= goal) break;
    }
    // Only plan parent summaries when the independent intervals still miss
    // the target. Parents can be nested when the compression window is small.
    for (const run of runs) {
      if (size <= goal) break;
      size = combineJobs(jobs, spanOf(run.start, run.end), size, goal, compression, displayedCost, available);
    }
    // Spend the remaining output allowance on more detail without changing the ranges.
    for (const job of jobs) {
      if (job.call.calls > 1) continue;
      const budget = Math.min(options.outputLimit, job.call.budget + Math.max(0, Math.floor(goal - size)));
      if (budget <= job.call.budget) continue;
      const more = compression.direct(job.span, budget);
      if (!more) continue;
      size += more.budget - job.call.budget;
      job.call = more;
    }
    if (accepting({ jobs, size, calls: jobs.reduce((sum, job) => sum + job.call.calls, 0) })) return best;
  }
  return best;
}

// Required messages split the transcript into separate ranges. Never collapse a
// range across a live input, an outstanding call, or its protocol response.
function localProjection(history: History, projection: Piece<ModelMessage[]>[], space: number): ModelMessage[] {
  const runs = eligibleRanges(projection, history, 2);
  const saved = new Set(history.summaries.map(keyOf));
  const costs = prefixCosts(projection.map(piece => piece.cost));
  let remaining = runs.reduce((sum, run) => sum + costOf(costs, run), 0);
  const selected: ModelMessage[] = [];
  let cursor = 0;
  for (const run of runs) {
    selected.push(...projection.slice(cursor, run.start).flatMap(piece => piece.value));
    cursor = run.end;
    const cost = costOf(costs, run);
    let allowance = Math.floor(space * cost / Math.max(1, remaining));
    remaining -= cost;
    // Retain an already compacted prefix when later batches fail.
    let start = run.start;
    while (start < run.end && saved.has(keyOf(itemAt(projection, start))) && itemAt(projection, start).cost <= allowance * .4) {
      const piece = itemAt(projection, start++);
      selected.push(...piece.value);
      allowance -= piece.cost;
      space -= piece.cost;
    }
    // Prefer complete recent blocks. Leave space for anchored excerpts of older evidence.
    let first = run.end;
    const keep = itemAt(costs, run.end) - itemAt(costs, start) <= allowance ? allowance : allowance * .6;
    while (first > start && itemAt(costs, run.end) - itemAt(costs, first - 1) <= keep) first--;
    const recent = itemAt(costs, run.end) - itemAt(costs, first);
    if (first > start) {
      const span = { start: itemAt(projection, start).start, end: itemAt(projection, first - 1).end };
      const budget = Math.min(8192, Math.floor(allowance - recent - summaryCost(history, span)));
      if (budget > 0) {
        const text = localDigest(history.blocks.slice(span.start, span.end), budget * 3);
        if (text) {
          const summary: HistorySummary = { ...history.range(span), text, method: 'local',
            sourceVersion: history.version(span), evidenceVersion: conversationEvidenceVersion };
          const message = summaryMessage(summary);
          selected.push(message);
          space -= messageCost(message);
          history.save(span, summary);
        }
      }
    }
    selected.push(...projection.slice(first, run.end).flatMap(piece => piece.value));
    space -= recent;
  }
  return selected.concat(projection.slice(cursor).flatMap(piece => piece.value));
}

export async function projectHistory(options: Options): Promise<{ messages: ModelMessage[]; summaries: HistorySummary[]; warning?: string }> {
  const { session, system, tools, signal, estimates, inputBudget } = options;
  signal.throwIfAborted();
  const limit = Math.floor(inputBudget / estimates.conversation);
  const trigger = Math.floor(Math.floor(inputBudget * .88) / estimates.conversation);
  const tokenEstimate = (size: number) => Math.ceil(size * estimates.conversation);
  if (!session.summaries?.length) {
    const messages = options.blocks.flatMap(block => block.messages);
    if (estimate(system, messages, tools) <= trigger) return { messages, summaries: [] };
  }
  const history = new History(options.blocks, session);
  let projection = history.transcript();
  let messages = projection.flatMap(piece => piece.value);
  const size = estimate(system, messages, tools);
  let local = false;
  if (size > trigger) {
    const required = options.blocks.filter(block => block.priority === 3).flatMap(block => block.messages);
    const floor = estimate(system, required, tools);
    if (floor > limit) throw new DiagnosticError('context-budget',
      `必要上下文估算 ${tokenEstimate(floor)} token，超出模型输入预算 ${inputBudget} token`);
    // The quarter-window target guides the planner only. The actual, calibrated
    // input size (including wrappers and tools) is what limits the final request.
    const target = Math.floor((Math.ceil(inputBudget * .25) - 1) / estimates.conversation);
    const goal = Math.max(floor, target - Math.min(96, Math.ceil(limit * .01)));
    try {
      const compression = new Compression(history, options);
      const plan = floor < trigger ? planCompression(projection, compression, size, goal) : undefined;
      if (plan) {
        const extra = Math.max(0, Math.floor((limit * .55 - plan.size) / plan.jobs.length));
        for (const job of plan.jobs) {
          const allowance = Math.max(job.call.budget,
            Math.min(job.call.budget + extra, Math.floor(job.removed / 2 - job.overhead)));
          const result = await compression.run(job.span, job.call, allowance);
          const summary: HistorySummary = { ...history.range(job.span), sourceVersion: history.version(job.span),
            evidenceVersion: conversationEvidenceVersion, ...result };
          if (messageCost(summaryMessage(summary)) < job.removed) history.save(job.span, summary);
        }
      }
    } catch {
      // Preserve successful subranges and stop sending more batches to a failed service.
      signal.throwIfAborted();
    }
    signal.throwIfAborted();
    projection = history.transcript();
    messages = projection.flatMap(piece => piece.value);
    // When even the required floor exceeds the trigger, keep any already
    // fitting context. Compressing it again could never reach the waterline.
    const threshold = floor < trigger ? trigger : limit;
    if (estimate(system, messages, tools) > threshold) {
      local = true;
      const space = Math.max(0, Math.floor((limit - floor) * .6) - 1);
      messages = localProjection(history, projection, space);
    }
    if (tokenEstimate(estimate(system, messages, tools)) > inputBudget) {
      local = true;
      messages = required;
    }
  }
  return { messages, summaries: history.summaries.map(piece => piece.value),
    ...(local && { warning: '本轮已在本地精简上下文，完整历史仍可按轮次读取。' }) };
}
