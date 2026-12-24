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
import { optionalField, evictOldest, itemAt } from '@mokrew/contracts/field-values';
import type { Input, Session, Turn } from '@mokrew/contracts/schema';
import { questionHistory } from '@mokrew/contracts/questions';
import { referenceLabel } from '@mokrew/contracts/references';
import { localCalendarDay, terminalReply, turnEndTime, turnOutcomeLabel } from '@mokrew/workbench/session-ui';
import type { TuiLineViewport, TuiMarkdownRow, TuiSurface } from '@mokrew/contracts/tui';
import type { Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import type { Tone } from './view.js';

export interface Row {
  text: string;
  tone?: Tone;
  wide?: boolean;
  rightWidth?: number;
  replyWidth?: number;
  markdown?: TuiMarkdownRow;
  anchor?: { id: string; inset: number };
}
type Translator = (label: Label, values?: Record<string, string | number>) => string;

export const clean = (value: string): string => value.replace(/\x1b\[[0-9;?]*[A-Za-z]/g, '').replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, '');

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
    && a.references.every((item, index) => referenceLabel(item) === referenceLabel(itemAt(b.references, index)));
}

function sameTranscript(a: Turn, b: Turn): boolean {
  return a === b || a.id === b.id && a.status === b.status && a.endedAt === b.endedAt && sameInput(a.input, b.input)
    && a.interruptedText === b.interruptedText && a.failureCode === b.failureCode
    && a.steps.length === b.steps.length && a.steps.every((step, index) => {
      const other = b.steps[index];
      return step === other || (step.kind === 'supplement' ? other?.kind === 'supplement' && sameInput(step.input, other.input)
        : other?.kind === 'assistant' && terminalReply(step) === terminalReply(other)
          && step.tools.length === other.tools.length && step.tools.every((call, i) =>
            call.uncertainty === other.tools[i]?.uncertainty
            && JSON.stringify(call.question) === JSON.stringify(other.tools[i]?.question)));
    }) && JSON.stringify(a.supplements) === JSON.stringify(b.supplements)
    && JSON.stringify(a.cancelledSupplements) === JSON.stringify(b.cancelledSupplements)
    && a.goalCheck?.status === b.goalCheck?.status;
}

interface ConversationHistory {
  turns: readonly Turn[];
  today: string;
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
  constructor(private readonly surface: TuiSurface) {}

  private prose(text: string, width: number, tone?: Tone): Row[] {
    return this.surface.markdown(clean(text).replaceAll('\t', '    '), width)
      .map(markdown => ({ text: markdown.text, ...optionalField('wide', markdown.wide), markdown, ...(tone !== undefined && { tone }) }));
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

  private rows(snapshot: Snapshot, session: Session, turn: Turn, width: number, tr: Translator, today: string): Row[] {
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
    const inner = timelineTextWidth(width);
    const reply = (id: string, text: string) => {
      const content = this.prose(text, inner, 'assistant');
      const longest = content.reduce((max, row) => Math.max(max, this.surface.textWidth(row.text)), 0);
      for (const row of content) row.replyWidth = Math.min(inner, longest);
      block(id, content, true);
    };
    block(turn.input.requestId, this.request(turn.input, width, tr));
    for (const [index, step] of turn.steps.entries()) {
      if (step.kind === 'supplement') { block(step.input.requestId, this.request(step.input, width, tr, tr('included')), true); continue }
      const text = terminalReply(step);
      if (text) reply(turn.id + ':reply:' + index, text);
      for (const call of step.tools) if (call.question?.answers) {
        block(turn.id + ':answer:' + call.id, this.prose(questionHistory(call.question, tr('questionSkipped')), inner), true);
      }
    }
    for (const input of turn.cancelledSupplements) block(input.requestId, this.request(input, width, tr, tr('notDelivered')), true);
    const stream = snapshot.streams[session.id];
    if (stream?.turnId === turn.id && turn.stage === 'model' && !settled(turn)) {
      const index = String(turn.steps.length);
      if (stream.text) reply(turn.id + ':reply:' + index, stream.text);
    }
    if (turn.interruptedText) reply(turn.id + ':interrupted', turn.interruptedText);
    const outcome = turnOutcomeLabel(turn);
    if (outcome) {
      const failed = turn.status === 'failed';
      block(turn.id + ':outcome', [{ text: (failed ? '× ' : '■ ') + tr(outcome), tone: failed ? 'danger' : 'muted' }], true);
    }
    if (turn.goalCheck?.status === 'failed') {
      block(turn.id + ':check-error', this.prose(tr('goalCheckUnavailable'), inner, 'danger'), true);
    }
    const end = turnEndTime(turn, today);
    if (end) {
      const label = tr('turnEndedAt', { time: end.short });
      block(turn.id + ':end', this.prose(this.surface.textWidth(label) <= inner ? label : end.short, inner, 'muted'));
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
    const today = localCalendarDay();
    const cached = this.caches.get(session.id);
    if (cached?.turns === session.turns && cached.today === today && cached.width === width && cached.language === language) return cached;
    // Runtime snapshots can contain new objects after a draft or settings write.
    // Retain the completed display blocks if the transcript prefix is identical.
    const reuse = cached?.width === width && cached.today === today && cached.language === language
      && session.turns.length >= cached.settled && cached.offsets.every((_offset, i) => {
        const turn = itemAt(session.turns, i);
        return settled(turn, session.activeTurnId) && sameTranscript(itemAt(cached.turns, i), turn);
      });
    const index = reuse ? cached.index : this.surface.lineViewport<Row>();
    const offsets = reuse ? cached.offsets : [];
    const blocks = reuse ? cached.blocks : new Map<string, { start: number; end: number }>();
    let count = reuse ? cached.settled : 0;
    let columns = reuse ? cached.columns : 0;
    for (; count < session.turns.length; count++) {
      const turn = itemAt(session.turns, count);
      if (!settled(turn, session.activeTurnId)) break;
      const rows = this.rows(snapshot, session, turn, width, tr, today);
      offsets.push({ id: turn.id, line: index.length });
      this.indexBlocks(blocks, rows, index.length);
      index.append(rows);
      for (const row of rows) if (row.wide) columns = Math.max(columns, this.surface.textWidth(row.text));
    }
    const history = { turns: session.turns, today, settled: count, width, language, columns, index, offsets, blocks };
    this.caches.delete(session.id);
    this.caches.set(session.id, history);
    if (this.caches.size > 8) evictOldest(this.caches);
    return history;
  }

  viewport(snapshot: Snapshot, session: Session, width: number, language: string, tr: Translator) {
    const history = this.history(snapshot, session, width, language, tr);
    const tail: Row[] = [];
    const offsets: ConversationHistory['offsets'] = [];
    const blocks: ConversationHistory['blocks'] = new Map<string, { start: number; end: number }>();
    let columns = history.columns;
    for (const turn of session.turns.slice(history.settled)) {
      offsets.push({ id: turn.id, line: history.index.length + tail.length });
      const rows = this.rows(snapshot, session, turn, width, tr, history.today);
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
