import { describeTool } from '@mokrew/workbench/tool-ui';
import type { Input, Session, ToolCall, Turn } from '@mokrew/contracts/schema';
import { referenceLabel } from '@mokrew/contracts/references';
import type { TuiLineViewport, TuiSurface } from '@mokrew/contracts/tui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import { activeTurn } from '@mokrew/workbench/session-ui';
import type { Tone } from './view.js';

export interface Row { text: string; tone?: Tone; wide?: boolean }
type Translator = (label: Label, values?: Record<string, string | number>) => string;

export const clean = (value: string): string => value.replace(/\x1b\[[0-9;?]*[A-Za-z]/g, '').replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, '');

export function reply(turn: Turn): string | undefined {
  if (turn.status !== 'complete') return undefined;
  const last = turn.steps.findLast(step => step.kind === 'assistant');
  return last?.kind === 'assistant' && !last.tools.length ? last.text || undefined : undefined;
}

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
  return a === b || a.text === b.text && a.references.length === b.references.length
    && a.references.every((item, index) => referenceLabel(item) === referenceLabel(b.references[index]!));
}

function sameTranscript(a: Turn, b: Turn): boolean {
  return a === b || a.id === b.id && sameInput(a.input, b.input) && reply(a) === reply(b)
    && a.steps.length === b.steps.length && a.steps.every((step, index) => {
      const other = b.steps[index];
      return step.kind === other?.kind && (step.kind === 'assistant' || other.kind === 'supplement' && sameInput(step.input, other.input));
    });
}

interface ConversationHistory {
  turns: readonly Turn[];
  settled: number;
  width: number;
  language: string;
  columns: number;
  index: TuiLineViewport<Row>;
  offsets: { id: string; line: number }[];
}

export class ConversationBody {
  private readonly caches = new Map<string, ConversationHistory>();
  constructor(private readonly surface: TuiSurface) {}

  private prose(text: string, width: number): Row[] {
    let code = false;
    return clean(text).split('\n').flatMap(line => {
      if (/^\s*```/.test(line)) {
        code = !code;
        return line.trim() === '```' ? [] : [{ text: line.trim().slice(3), tone: 'muted' }];
      }
      if (code || /^\s*\|.*\|\s*$/.test(line)) return [{ text: line, wide: true }];
      return this.surface.wrap(line, width).map(text => ({ text }));
    });
  }

  private request(input: Input, width: number, tr: Translator): Row[] {
    return [
      { text: tr('you'), tone: 'accent' },
      ...this.prose(input.text, width),
      ...input.references.flatMap(ref => this.surface.wrap('↳ ' + clean(referenceLabel(ref)), width)
        .map(text => ({ text, tone: 'muted' as const }))),
    ];
  }

  private rows(turn: Turn, width: number, tr: Translator): Row[] {
    const result = this.request(turn.input, width, tr);
    for (const step of turn.steps) if (step.kind === 'supplement') result.push(...this.request(step.input, width, tr));
    const answer = reply(turn);
    if (answer) result.push({ text: 'Echo', tone: 'accent' }, ...this.prose(answer, width));
    result.push({ text: '' });
    return result;
  }

  private history(session: Session, width: number, language: string, tr: Translator): ConversationHistory {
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
    let count = reuse ? cached.settled : 0;
    let columns = reuse ? cached.columns : 0;
    for (; count < session.turns.length; count++) {
      const turn = session.turns[count]!;
      if (!settled(turn, session.activeTurnId)) break;
      const rows = this.rows(turn, width, tr);
      offsets.push({ id: turn.id, line: index.length });
      index.append(rows);
      for (const row of rows) if (row.wide) columns = Math.max(columns, this.surface.textWidth(row.text));
    }
    const history = { turns: session.turns, settled: count, width, language, columns, index, offsets };
    this.caches.delete(session.id);
    this.caches.set(session.id, history);
    if (this.caches.size > 8) this.caches.delete(this.caches.keys().next().value!);
    return history;
  }

  viewport(snapshot: Snapshot, session: Session, width: number, language: string, tr: Translator) {
    const history = this.history(session, width, language, tr);
    const tail: Row[] = [];
    const offsets: ConversationHistory['offsets'] = [];
    let columns = history.columns;
    for (const turn of session.turns.slice(history.settled)) {
      offsets.push({ id: turn.id, line: history.index.length + tail.length });
      const rows = this.rows(turn, width, tr);
      if (turn.status === 'running' || turn.status === 'waiting' || turn.status === 'stopping') {
        rows.splice(Math.max(0, rows.length - 1), 0, progress(snapshot, session, turn, tr));
      }
      tail.push(...rows);
      for (const row of rows) if (row.wide) columns = Math.max(columns, this.surface.textWidth(row.text));
    }
    const locate = (line: number) => {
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
    return {
      length: history.index.length + tail.length, columns,
      locate,
      offset(id: string) { return history.offsets.find(item => item.id === id)?.line ?? offsets.find(item => item.id === id)?.line },
      slice(start: number, end: number) {
        const rows = history.index.slice(start, end);
        if (end > history.index.length) rows.push(...tail.slice(Math.max(0, start - history.index.length), end - history.index.length));
        return rows;
      },
    };
  }
}

export function currentTurn(snapshot: Snapshot, id?: string) {
  const session = snapshot.sessions.find(item => item.id === id && !item.archive);
  return activeTurn(session);
}
