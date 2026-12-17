import { describeTool, goalCheckLog, isTerminalRun } from '@mokrew/workbench/tool-ui';
import { obj, str } from '@mokrew/contracts/json-values';
import type { GoalCheck, Input, Session, ToolCall, Turn } from '@mokrew/contracts/schema';
import { questionHistory } from '@mokrew/contracts/questions';
import { referenceLabel } from '@mokrew/contracts/references';
import { goalCheckLabel, turnOutcomeLabel } from '@mokrew/workbench/session-ui';
import type { TuiLineViewport, TuiMarkdownRow, TuiSurface } from '@mokrew/contracts/tui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Marker, Tone } from './view.js';

export interface OutputSource { resource: string; title: string; result?: boolean }
export interface Row {
  text: string;
  tone?: Tone;
  wide?: boolean;
  rightWidth?: number;
  panel?: { kind: 'assistant' | 'detail' | 'aside'; width: number };
  marker?: Marker;
  markdown?: TuiMarkdownRow;
  anchor?: { id: string; inset: number };
  disclosure?: string;
  output?: OutputSource;
}
type Translator = (label: Label, values?: Record<string, string | number>) => string;

export const clean = (value: string): string => value.replace(/\x1b\[[0-9;?]*[A-Za-z]/g, '').replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, '');

function toolDescription(target: string): string {
  return target.replace(/[\r\n]+/g, ' ').replace(/https?:\/\/[^/\s:@]+:[^/\s@]+@/gi, 'https://••••@')
    .replace(/((?:token|secret|api[_-]?key|password)[=: ]+)[^\s]+/gi, '$1••••').slice(0, 160);
}

function toolMarker(tool: ToolCall): Marker {
  if (tool.state === 'uncertain' || tool.uncertainty) return { text: '?', tone: 'warning' };
  if (tool.state === 'permission') return { text: '!', tone: 'warning' };
  if (tool.question && !tool.question.answers) return { text: '?', tone: 'info' };
  if (tool.state === 'running') return { text: '…', tone: 'info' };
  if (tool.state === 'pending') return { text: '○', tone: 'muted' };
  if (!tool.result?.ok || tool.result.failure) return { text: '×', tone: 'danger' };
  if (isTerminalRun(tool.name)) {
    const value = { ...obj(tool.result.summary), ...obj(tool.result.value) };
    if (value.status === 'running' || value.status === 'starting') return { text: '…', tone: 'info' };
    if (typeof value.code === 'number' && value.code !== 0 || value.signal) return { text: '×', tone: 'danger' };
  }
  return { text: '✓', tone: 'success' };
}

function toolRow(snapshot: Snapshot, session: Session, tool: ToolCall, tr: Translator, open: boolean): Row {
  const { title, target, statusText } = describeTool(snapshot, session, tool, tr);
  const marker = toolMarker(tool);
  return {
    text: [title, toolDescription(target), statusText === tr('completed') ? '' : statusText].filter(Boolean).join(' · '),
    tone: marker.tone === 'danger' || marker.tone === 'warning' ? marker.tone : 'secondary',
    marker: { ...marker, open },
  };
}

export function goalTone(label: Label): Tone {
  switch (label) {
    case 'goalBlocked': case 'goalCheckFailed': case 'goalRunFailed': return 'danger';
    case 'goalComplete': return 'success';
    case 'goalGap': case 'goalPartial': return 'warning';
    case 'goalPaused': case 'goalQueued': case 'goalCheckStopped': return 'muted';
    default: return 'info';
  }
}

const timelineTextWidth = (width: number) => Math.max(2, width - 4);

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
    else this.shown.delete(id + ':log');
    this.caches.delete(session);
  }

  private prose(text: string, width: number, tone?: Tone): Row[] {
    return this.surface.markdown(clean(text).replaceAll('\t', '    '), width)
      .map(markdown => ({ text: markdown.text, wide: markdown.wide, markdown, tone }));
  }

  private request(input: Input, width: number, tr: Translator, status?: string): Row[] {
    if (input.source.kind === 'goal') {
      const label = '↳ ' + tr('goalContinuation');
      const room = width - this.surface.textWidth(label) - 2;
      const text = room < 4 ? label : '─'.repeat(Math.floor(room / 2)) + ' ' + label + ' ' + '─'.repeat(Math.ceil(room / 2));
      return [{ text, tone: 'muted' }];
    }
    const rows: Row[] = [];
    const limit = Math.min(80, Math.floor(width * .9));
    const append = (value: string, tone: 'user' | 'muted') => {
      const padding = tone === 'user' ? 2 : 0;
      const lines = this.surface.wrap(clean(value).replaceAll('\t', '    '), limit - padding);
      // Anchor the whole message on the right, keeping its wrapped lines left-aligned.
      const rightWidth = lines.reduce((longest, line) => Math.max(longest, this.surface.textWidth(line)), 0) + padding;
      for (const text of lines) rows.push({ text, tone, rightWidth });
    };
    if (input.directive === 'goal') append(tr('goal'), 'muted');
    for (const ref of input.references) append('↳ ' + referenceLabel(ref), 'muted');
    if (input.text.trim()) append(input.text, 'user');
    if (status) append(status, 'muted');
    return rows;
  }

  private details(snapshot: Snapshot, session: Session, turn: Turn, tool: ToolCall, width: number, tr: Translator): Row[] {
    if (tool.question) return this.prose(questionHistory(tool.question, tr('questionSkipped')), width);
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

  private goalDetails(check: GoalCheck, width: number, tr: Translator): Row[] {
    if (check.status === 'running') return this.prose(tr('goalCheckingNow'), width, 'muted');
    if (check.status === 'failed') return this.prose(tr('goalCheckUnavailable'), width, 'danger');
    const { result } = check;
    const skipped = result?.skipped?.map(({ item, reason }) => item + ' · ' + reason);
    const rows: Row[] = [];
    for (const [label, items] of [['goalEvidence', result?.evidence], ['goalGaps', result?.gaps],
      ['goalSkipped', skipped], ['goalNotes', result?.notes]] as const) {
      if (items?.length) rows.push(...this.prose(tr(label) + '\n' + items.map(item => '- ' + item).join('\n'), width));
    }
    return rows;
  }

  private rows(snapshot: Snapshot, session: Session, turn: Turn, width: number, language: string, tr: Translator): Row[] {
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
    // Replies have two cells of padding on either side. A detail rail takes the same
    // four cells on the left, so wide code, tables and tool output share one pager.
    const inner = timelineTextWidth(width);
    const panel = (id: string, kind: 'assistant' | 'detail' | 'aside', content: Row[]) => {
      const longest = content.reduce((max, row) => Math.max(max, this.surface.textWidth(row.text)), 0);
      const frame = { kind, width: Math.min(inner, longest) };
      for (const row of content) row.panel = frame;
      block(id, content, kind === 'assistant');
    };
    const reply = (id: string, text: string) => panel(id, 'assistant', this.prose(text, inner, 'assistant'));
    const thought = (step: string, text?: string) => {
      if (!text?.trim()) return;
      const id = turn.id + ':thought:' + step;
      const show = this.shown.has(id);
      block(id, [{ text: tr('modelReasoning'), tone: 'muted', disclosure: id, marker: { text: show ? '▾' : '▸', tone: 'muted' } }], true);
      if (show) panel(id + ':body', 'aside', this.prose(text, inner, 'muted'));
    };
    block(turn.input.requestId, this.request(turn.input, width, tr));
    for (const [index, step] of turn.steps.entries()) {
      if (step.kind === 'supplement') { block(step.input.requestId, this.request(step.input, width, tr), true); continue }
      const key = String(index);
      thought(key, step.reasoning);
      if (step.text) reply(turn.id + ':reply:' + key, step.text);
      for (const tool of step.tools) {
        const id = turn.id + ':tool:' + tool.id;
        const show = this.shown.has(id);
        block(id, [{ ...toolRow(snapshot, session, tool, tr, show), disclosure: id }], rows.at(-1)?.panel?.kind === 'assistant');
        if (show) {
          const output = this.details(snapshot, session, turn, tool, inner, tr);
          panel(id + ':body', 'detail', output.length ? output : [{ text: tr('none'), tone: 'muted' }]);
        }
      }
    }
    for (const input of turn.supplements) block(input.requestId, this.request(input, width, tr, tr('received')), true);
    for (const input of turn.cancelledSupplements) block(input.requestId, this.request(input, width, tr), true);
    const stream = snapshot.streams[session.id];
    if (stream?.turnId === turn.id && turn.stage === 'model' && !settled(turn)) {
      const index = String(turn.steps.length);
      thought(index, stream.reasoning);
      if (stream.text) reply(turn.id + ':reply:' + index, stream.text);
    }
    if (['running', 'waiting', 'stopping'].includes(turn.status)
      && (turn.stage === 'model' && !(stream?.turnId === turn.id && stream.text) || turn.status === 'stopping')) {
      const label = turn.status === 'stopping' ? 'stopping' : 'generatingReply';
      block(turn.id + ':progress', [{ text: '… ' + tr(label), tone: 'muted' }], true);
    }
    if (turn.interruptedText) reply(turn.id + ':interrupted', turn.interruptedText);
    const outcome = turnOutcomeLabel(turn);
    if (outcome) {
      const failed = turn.status === 'failed';
      block(turn.id + ':outcome', [{ text: (failed ? '× ' : '■ ') + tr(outcome), tone: failed ? 'danger' : 'muted' }], true);
    }
    const check = turn.goalCheck;
    if (check) {
      const id = turn.id + ':goal-check:' + check.turnId;
      const shown = this.shown.has(id);
      const skipped = check.result?.skipped?.length;
      const brief = !shown && [check.result?.gaps[0], skipped && tr('goalSkippedCount', { count: skipped })].filter(Boolean).join(' · ');
      const label = goalCheckLabel(check);
      const title = [tr('goalCheck'), tr(label), brief && clean(brief).replace(/\s+/gu, ' ')].filter(Boolean).join(' · ');
      block(id, [{ text: title, tone: 'normal', disclosure: id,
        marker: { text: '◎', tone: goalTone(label), open: shown } }], true);
      if (shown) {
        const logId = id + ':log';
        const log = goalCheckLog(snapshot, session, check, tr, language);
        const audit = log.length > 0 && this.shown.has(logId);
        const body = audit ? log.flatMap(({ text, statusText }) => {
          const line = statusText ? toolDescription(text) + ' · ' + statusText : text;
          return this.surface.wrap(clean(line), inner).map(text => ({ text, tone: 'muted' as const }));
        }) : this.goalDetails(check, inner, tr);
        if (!body.length && !log.length) body.push({ text: tr('goalNoLog'), tone: 'muted' });
        panel(id + ':body', 'aside', body);
        if (log.length) panel(logId, 'aside', [{ text: audit ? '← ' + tr('goalDetails') : tr('goalAudit') + ' →', tone: 'accent', disclosure: logId }]);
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
      const rows = this.rows(snapshot, session, turn, width, language, tr);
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
      const rows = this.rows(snapshot, session, turn, width, language, tr);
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
      length: history.index.length + tail.length, columns, textWidth: timelineTextWidth(width),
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
