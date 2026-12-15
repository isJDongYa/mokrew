import { describeTool, isTerminalRun } from '@mokrew/workbench/tool-ui';
import { obj, str } from '@mokrew/contracts/json-values';
import type { Input, Session, ToolCall, Turn } from '@mokrew/contracts/schema';
import { referenceLabel } from '@mokrew/contracts/references';
import { goalCheckLabel, turnOutcomeLabel } from '@mokrew/workbench/session-ui';
import type { TuiLineViewport, TuiMarkdownRow, TuiSurface } from '@mokrew/contracts/tui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Tone } from './view.js';

export interface OutputSource { resource: string; title: string; result?: boolean }
export interface Row {
  text: string;
  tone?: Tone;
  wide?: boolean;
  markdown?: TuiMarkdownRow;
  anchor?: { id: string; inset: number };
  disclosure?: string;
  output?: OutputSource;
}
type Translator = (label: Label, values?: Record<string, string | number>) => string;

export const clean = (value: string): string => value.replace(/\x1b\[[0-9;?]*[A-Za-z]/g, '').replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, '');

function toolLine(snapshot: Snapshot, session: Session, tool: ToolCall, tr: Translator): string {
  const { title, target, statusText } = describeTool(snapshot, session, tool, tr);
  const description = target.replace(/[\r\n]+/g, ' ').replace(/https?:\/\/[^/\s:@]+:[^/\s@]+@/gi, 'https://••••@')
    .replace(/((?:token|secret|api[_-]?key|password)[=: ]+)[^\s]+/gi, '$1••••').slice(0, 160);
  return [title, description, statusText].filter(Boolean).join(' · ');
}

export function progress(snapshot: Snapshot, session: Session, turn: Turn, tr: Translator): Row {
  const tools = turn.steps.findLast(step => step.kind === 'assistant');
  const calls = tools?.kind === 'assistant' ? tools.tools : [];
  const approval = calls.find(call => call.state === 'permission');
  if (approval && turn.status === 'waiting') return { text: toolLine(snapshot, session, approval, tr), tone: 'accent' };
  if (turn.status === 'stopping') return { text: tr('stopping'), tone: 'muted' };
  const running = calls.filter(call => call.state === 'running');
  const current = running.length ? running : turn.stage === 'tools' ? calls.filter(call => call.state === 'pending').slice(0, 1) : [];
  if (current.length) {
    const text = current.slice(0, 2).map(call => toolLine(snapshot, session, call, tr)).join(' ｜ ');
    return { text: text + (current.length > 2 ? ' · +' + (current.length - 2) : ''), tone: 'accent' };
  }
  return { text: tr('generatingReply'), tone: 'muted' };
}

function settled(turn: Turn, activeId?: string): boolean {
  return turn.id !== activeId && (turn.status === 'complete' || turn.status === 'stopped' || turn.status === 'failed');
}

function sameInput(a: Input, b: Input): boolean {
  return a === b || a.text === b.text && a.source.kind === b.source.kind && a.directive === b.directive && a.references.length === b.references.length
    && a.references.every((item, index) => referenceLabel(item) === referenceLabel(b.references[index]!));
}

function sameTranscript(a: Turn, b: Turn): boolean {
  return a === b || a.id === b.id && a.status === b.status && sameInput(a.input, b.input)
    && a.interruptedText === b.interruptedText && a.failureCode === b.failureCode
    && a.steps.length === b.steps.length && a.steps.every((step, index) => {
      const other = b.steps[index];
      return step === other || (step.kind === 'supplement' ? other?.kind === 'supplement' && sameInput(step.input, other.input)
        : other?.kind === 'assistant' && step.text === other.text && step.reasoning === other.reasoning
          && JSON.stringify(step.tools) === JSON.stringify(other.tools));
    }) && JSON.stringify(a.supplements) === JSON.stringify(b.supplements)
    && JSON.stringify(a.cancelledSupplements) === JSON.stringify(b.cancelledSupplements)
    && JSON.stringify(a.goalCheck) === JSON.stringify(b.goalCheck);
}

interface ConversationHistory {
  turns: readonly Turn[];
  settled: number;
  width: number;
  language: string;
  columns: number;
  index: TuiLineViewport<Row>;
  offsets: { id: string; line: number }[];
  blocks: Map<string, { start: number; end: number }>;
}

export class ConversationBody {
  private readonly caches = new Map<string, ConversationHistory>();
  private readonly shown = new Set<string>();
  constructor(private readonly surface: TuiSurface) {}

  toggle(session: string, id: string): void {
    if (!this.shown.delete(id)) this.shown.add(id);
    this.caches.delete(session);
  }

  private prose(text: string, width: number, tone?: Tone): Row[] {
    return this.surface.markdown(clean(text).replaceAll('\t', '    '), width)
      .map(markdown => ({ text: markdown.text, wide: markdown.wide, markdown, tone }));
  }

  private request(input: Input, width: number): Row[] {
    return [
      ...(input.text ? this.prose(input.text, width, 'accent') : []),
      ...input.references.flatMap(ref => this.surface.wrap('↳ ' + clean(referenceLabel(ref)), width)
        .map(text => ({ text, tone: 'muted' as const }))),
    ];
  }

  private details(snapshot: Snapshot, session: Session, turn: Turn, tool: ToolCall, width: number, tr: Translator): Row[] {
    const result = tool.result;
    const output = snapshot.terminalStreams[session.id];
    const live = output?.turnId === turn.id && output.callId === tool.id && tool.state === 'running' ? output.text : undefined;
    const value = obj(result?.value);
    const terminal = isTerminalRun(tool.name);
    const stdout = str(value.stdout);
    const stderr = str(value.stderr);
    const text = live ?? (terminal && (stdout || stderr) ? [stdout, stderr].filter(Boolean).join('\n') : result?.text);
    const rows = text ? terminal ? clean(text.replace(/\r\n?/gu, '\n')).replaceAll('\t', '    ').split('\n')
      .map(text => ({ text, wide: true })) : this.prose(text, width) : [];
    const outputRows: Row[] = [];
    if (result?.detailResource) outputRows.push({ text: tr('toolReadOutput'), tone: 'accent',
      output: { resource: result.detailResource, title: tr('toolDetails'), result: true } });
    for (const file of result?.outputFiles ?? []) outputRows.push({ text: tr('toolReadOutput') + ' · ' + file.name, tone: 'accent',
      output: { resource: file.resource, title: file.name } });
    return [...rows, ...outputRows];
  }

  private rows(snapshot: Snapshot, session: Session, turn: Turn, width: number, tr: Translator): Row[] {
    const rows: Row[] = [];
    const block = (id: string, content: Row[], separate = false) => {
      if (!content.length) return;
      let inset = 0;
      if (separate && rows.length) rows.push({ text: '' });
      for (const row of content) {
        rows.push({ ...row, anchor: { id, inset } });
        inset += row.text.length;
      }
    };
    const thought = (step: string, text?: string) => {
      if (!text?.trim()) return;
      const id = turn.id + ':thought:' + step;
      const show = this.shown.has(id);
      block(id, [{ text: (show ? '▾ ' : '▸ ') + tr('modelReasoning'), tone: 'muted', disclosure: id }], true);
      if (show) block(id + ':body', this.prose(text, width, 'muted'));
    };
    const source = turn.input.source.kind === 'goal' ? 'goalContinuation' : turn.input.directive === 'goal' ? 'goal' : undefined;
    block(turn.input.requestId, [...(source ? [{ text: tr(source), tone: 'muted' as const }] : []), ...this.request(turn.input, width)]);
    for (const [index, step] of turn.steps.entries()) {
      if (step.kind === 'supplement') { block(step.input.requestId, this.request(step.input, width), true); continue }
      const key = String(index);
      thought(key, step.reasoning);
      if (step.text) block(turn.id + ':reply:' + key, this.prose(step.text, width), true);
      for (const tool of step.tools) {
        const id = turn.id + ':tool:' + tool.id;
        const show = this.shown.has(id);
        block(id, [{ text: (show ? '▾ ' : '▸ ') + toolLine(snapshot, session, tool, tr), disclosure: id,
          tone: tool.result?.ok === false ? 'danger' : tool.readOnly && tool.state === 'done' ? 'muted' : 'accent' }]);
        if (show) {
          const output = this.details(snapshot, session, turn, tool, width, tr);
          block(id + ':body', output.length ? output : [{ text: tr('none'), tone: 'muted' }]);
        }
      }
    }
    for (const input of turn.supplements) block(input.requestId, [{ text: tr('received'), tone: 'muted' }, ...this.request(input, width)], true);
    for (const input of turn.cancelledSupplements) block(input.requestId, this.request(input, width), true);
    const stream = snapshot.streams[session.id];
    if (stream?.turnId === turn.id && turn.stage === 'model' && !settled(turn)) {
      const index = String(turn.steps.length);
      thought(index, stream.reasoning);
      if (stream.text) block(turn.id + ':reply:' + index, this.prose(stream.text, width), true);
    }
    if (['running', 'waiting', 'stopping'].includes(turn.status)
      && (turn.stage === 'model' && !(stream?.turnId === turn.id && stream.text) || turn.status === 'stopping')) {
      block(turn.id + ':progress', [progress(snapshot, session, turn, tr)], true);
    }
    if (turn.interruptedText) block(turn.id + ':interrupted', this.prose(turn.interruptedText, width), true);
    const outcome = turnOutcomeLabel(turn);
    if (outcome) block(turn.id + ':outcome', [{ text: tr(outcome), tone: turn.status === 'failed' ? 'danger' : 'muted' }]);
    const check = turn.goalCheck;
    if (check) {
      const id = turn.id + ':goal-check';
      const shown = this.shown.has(id);
      block(id, [{ text: (shown ? '▾ ' : '▸ ') + tr('goalCheck') + ' · ' + tr(goalCheckLabel(check)), tone: 'muted', disclosure: id }], true);
      if (shown) {
        if (check.usage?.total !== undefined) block(id + ':usage', [{ text: tr('goalUsage') + ' · ' + check.usage.total, tone: 'muted' }]);
        const missing = check.usageAttempts?.filter(attempt => attempt.usage?.total === undefined).length;
        if (missing) block(id + ':unreported', [{ text: tr('providerUnreported') + ' · ' + missing, tone: 'muted' }]);
        for (const [label, items] of [['goalEvidence', check.result?.evidence], ['goalGaps', check.result?.gaps], ['goalNotes', check.result?.notes]] as const) {
          if (items?.length) block(id + ':' + label, this.prose(tr(label) + '\n' + items.map(item => '- ' + item).join('\n'), width));
        }
        for (const step of check.steps ?? []) {
          if (step.kind !== 'assistant') continue;
          if (step.text) block(id + ':reply', this.prose(step.text, width));
          for (const call of step.tools) {
            const toolId = id + ':tool:' + call.id;
            const open = this.shown.has(toolId);
            block(toolId, [{ text: (open ? '▾ ' : '▸ ') + toolLine(snapshot, session, call, tr), tone: 'muted', disclosure: toolId }]);
            if (open) block(toolId + ':body', this.details(snapshot, session, turn, call, width, tr));
          }
        }
      }
    }
    rows.push({ text: '' });
    return rows;
  }

  private indexBlocks(blocks: ConversationHistory['blocks'], rows: Row[], start: number): void {
    rows.forEach((row, index) => {
      if (!row.anchor) return;
      const found = blocks.get(row.anchor.id);
      if (found) found.end = start + index + 1;
      else blocks.set(row.anchor.id, { start: start + index, end: start + index + 1 });
    });
  }

  private history(snapshot: Snapshot, session: Session, width: number, language: string, tr: Translator): ConversationHistory {
    const cached = this.caches.get(session.id);
    if (cached?.turns === session.turns && cached.width === width && cached.language === language) return cached;
    // Runtime snapshots can contain new objects after a draft or settings write.
    // Retain the completed display blocks if the transcript prefix is identical.
    const reuse = cached?.width === width && cached.language === language
      && session.turns.length >= cached.settled && cached.offsets.every((_offset, i) => {
        const turn = session.turns[i]!;
        return settled(turn, session.activeTurnId) && sameTranscript(cached.turns[i]!, turn);
      });
    const index = reuse ? cached.index : this.surface.lineViewport<Row>();
    const offsets = reuse ? cached.offsets : [];
    const blocks = reuse ? cached.blocks : new Map<string, { start: number; end: number }>();
    let count = reuse ? cached.settled : 0;
    let columns = reuse ? cached.columns : 0;
    for (; count < session.turns.length; count++) {
      const turn = session.turns[count]!;
      if (!settled(turn, session.activeTurnId)) break;
      const rows = this.rows(snapshot, session, turn, width, tr);
      offsets.push({ id: turn.id, line: index.length });
      this.indexBlocks(blocks, rows, index.length);
      index.append(rows);
      for (const row of rows) if (row.wide) columns = Math.max(columns, this.surface.textWidth(row.text));
    }
    const history = { turns: session.turns, settled: count, width, language, columns, index, offsets, blocks };
    this.caches.delete(session.id);
    this.caches.set(session.id, history);
    if (this.caches.size > 8) this.caches.delete(this.caches.keys().next().value!);
    return history;
  }

  viewport(snapshot: Snapshot, session: Session, width: number, language: string, tr: Translator) {
    const history = this.history(snapshot, session, width, language, tr);
    const tail: Row[] = [];
    const offsets: ConversationHistory['offsets'] = [];
    const blocks: ConversationHistory['blocks'] = new Map();
    let columns = history.columns;
    for (const turn of session.turns.slice(history.settled)) {
      offsets.push({ id: turn.id, line: history.index.length + tail.length });
      const rows = this.rows(snapshot, session, turn, width, tr);
      this.indexBlocks(blocks, rows, history.index.length + tail.length);
      tail.push(...rows);
      for (const row of rows) if (row.wide) columns = Math.max(columns, this.surface.textWidth(row.text));
    }
    const turnAt = (line: number) => {
      let low = 0;
      const count = history.offsets.length + offsets.length;
      let high = count;
      const at = (i: number) => i < history.offsets.length ? history.offsets[i] : offsets[i - history.offsets.length];
      while (low < high) {
        const mid = (low + high) >>> 1;
        if ((at(mid)?.line ?? Infinity) <= line) low = mid + 1;
        else high = mid;
      }
      return at(Math.max(0, low - 1));
    };
    const slice = (start: number, end: number) => {
      const rows = history.index.slice(start, end);
      if (end > history.index.length) rows.push(...tail.slice(Math.max(0, start - history.index.length), end - history.index.length));
      return rows;
    };
    return {
      length: history.index.length + tail.length, columns,
      locate(line: number) {
        const at = slice(line, line + 2).find(row => row.anchor)?.anchor;
        const turn = turnAt(line);
        return at ?? (turn && { id: turn.id, inset: line - turn.line });
      },
      offset(id: string, inset: number) {
        const block = history.blocks.get(id) ?? blocks.get(id);
        if (!block) {
          if (id.endsWith(':body')) {
            const header = id.slice(0, -5);
            return (history.blocks.get(header) ?? blocks.get(header))?.start;
          }
          const turn = history.offsets.find(item => item.id === id) ?? offsets.find(item => item.id === id);
          return turn ? turn.line + inset : undefined;
        }
        let low = block.start;
        let high = block.end;
        while (low < high) {
          const mid = (low + high) >>> 1;
          if ((slice(mid, mid + 1)[0]?.anchor?.inset ?? Infinity) <= inset) low = mid + 1; else high = mid;
        }
        return Math.max(block.start, low - 1);
      },
      slice,
    };
  }
}
