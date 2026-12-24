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
import { approvalForSession, createApprovalReview, type ApprovalReview } from '@mokrew/workbench/approval-ui';
import { say, type Label, type Snapshot } from '@mokrew/workbench/workbench-ui';

const tr = (key: Label, args?: Record<string, string | number>) => say('zh-CN', key, args);

// Keep model-supplied control characters visible and inert.
function line(text: string, style = '', prefix = '  ') {
  const output = process.stderr;
  const safe = text.replace(/\r\n/gu, '\n').replace(/[\x00-\x09\x0b-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069]/gu,
    char => '\\u' + char.charCodeAt(0).toString(16).padStart(4, '0'));
  const color = style && !('NO_COLOR' in process.env) && process.env.TERM !== 'dumb';
  let rows = 0;
  for (const part of safe.split('\n')) {
    // Soft-wrap before the terminal does so only our own rows are redrawn.
    const width = Math.max(2, (output.columns || 80) - prefix.length - 1);
    let value = '', used = 0;
    const flush = () => {
      const body = prefix + value;
      output.write((color ? '\x1b[' + style + 'm' + body + '\x1b[0m' : body) + '\n');
      rows++;
      value = '';
      used = 0;
    };
    for (const char of part) {
      const cells = char.charCodeAt(0) < 128 ? 1 : 2;
      if (used + cells > width) flush();
      value += char;
      used += cells;
    }
    flush();
  }
  return rows;
}

export class ApprovalPrompt {
  private rows = 0;
  private width = 0;
  decision?: boolean;
  private constructor(readonly key: string, readonly review: ApprovalReview) {}

  static open(snapshot: Snapshot, sessionId: string, key: string) {
    const session = snapshot.sessions.find(item => item.id === sessionId);
    const source = approvalForSession(snapshot, session);
    if (!source) return;
    const review = createApprovalReview(snapshot, source, tr);
    const prompt = new ApprovalPrompt(key, review);
    line('◆ ' + (review.kind === 'once' ? tr('approvalOnceRequired') + '  ' : '') + review.title, '1;33', '');
    for (const row of review.lines) {
      const tone = row.kind === 'reason' ? '33' : row.kind === 'command' ? '1' : row.kind === 'target' ? '36' : '2';
      line(row.text, tone);
    }
    if (review.note && review.kind !== 'connection') line(review.note, '2');
    prompt.actions();
    return prompt;
  }

  private actions() {
    const { range, allow, deny, kind } = this.review;
    const output = process.stderr;
    if (this.rows && this.rows < output.rows && this.width === output.columns && process.env.TERM !== 'dumb') {
      output.write('\x1b[1A\r\x1b[2K'.repeat(this.rows));
    }
    this.width = output.columns;
    this.rows = 0;
    if (range) {
      const choices = [range.summary];
      if (range.targets.length > 1) choices.push('[T] 切换对象');
      if (range.scopes.length > 1) choices.push('[S] 切换范围');
      this.rows += line(choices.join('   '), range.wider ? '33' : '36');
      if (range.wider) for (const text of [range.hint, ...range.directories]) this.rows += line(text, '33');
    }
    this.rows += line('[Y] ' + allow + '   [N] ' + deny + '   [Esc] 退出等待', kind === 'stop' ? '1;31' : '1');
  }

  input(key: string) {
    if (this.decision !== undefined) return;
    const { range } = this.review;
    if (key === 'y' || key === 'n') { this.decision = key === 'y'; return }
    if (key === 't' && range && range.targets.length > 1) {
      range.target = range.targets.find(value => value !== range.target) ?? range.target;
    } else if (key === 's' && range && range.scopes.length > 1) {
      range.scope = range.scopes.find(value => value !== range.scope) ?? range.scope;
    } else return;
    this.actions();
  }

  finish(accepted?: boolean) {
    if (accepted === undefined) line('此请求已结束', '2');
    else line(accepted ? '✓ 已允许' : '已拒绝', accepted ? '32' : '2');
  }
}
