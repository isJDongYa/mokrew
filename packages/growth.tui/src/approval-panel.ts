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
import type { ApprovalReview } from '@mokrew/workbench/approval-ui';
import type { Label } from '@mokrew/workbench/workbench-ui';
import type { Choice, Pages, Tone, View } from './view.js';
import { clean } from './conversation.js';

type Line = { text: string; tone: Tone };

export class ApprovalPanel {
  private settings = false;
  private readonly pages: Pages = { v: 0, h: 0 };
  private submitting = false;

  constructor(readonly review: ApprovalReview, private tr: (key: Label) => string,
    private decide: (allow: boolean) => Promise<void>) {}

  private async resolve(allow: boolean) {
    if (this.submitting) return;
    this.submitting = true;
    try { await this.decide(allow) } finally { this.submitting = false }
  }

  paint(view: View, active: boolean): void {
    const { surface, frame } = view;
    const { title, kind, lines, range, allow, deny, note } = this.review;
    const measure = (text: string) => surface.textWidth(text);
    const maximum = frame.rows >= 12 ? frame.rows - 2 : frame.rows;
    const width = Math.min(frame.columns - 2, 78);
    const pad = width >= 48 ? 3 : 1;
    const inner = width - 2 * pad;
    const body: Line[] = [];
    const add = (text: string, tone: Tone) => {
      for (const part of surface.wrap(clean(text).replaceAll('\t', '    '), inner)) body.push({ text: part, tone });
    };
    add(title, 'normal');
    for (const row of lines) add(row.text, row.kind === 'reason' ? 'warning' : row.kind === 'command' ? 'info' : 'secondary');
    if (note && kind !== 'connection') add(note, 'muted');

    const groups: { name: string; values: Choice[] }[] = [];
    const editable = range && (range.targets.length > 1 || range.scopes.length > 1);
    const summary = range ? (editable ? this.settings ? '▾ ' : '▸ ' : '') + range.summary : '';
    const yes = Math.min(measure(allow) + 4, Math.ceil(inner / 2));
    const no = Math.min(measure(deny) + 4, inner - yes - 1);
    const beside = inner >= yes + no + 4 + measure(summary);
    const separate = range && !beside && maximum >= 7 ? 1 : 0;
    if (range) {
      const { targets, scopes, labels } = range;
      if (!beside && !separate) add(range.summary, 'secondary');
      const option = (id: string, label: string, selected: boolean, choose: () => void): Choice => ({
        id, label: (selected ? '● ' : '○ ') + label, tone: selected ? 'accent' : 'secondary', close: false,
        use: () => { choose(); this.pages.v = 0 },
      });
      if (this.settings && maximum >= 7) {
        if (targets.length > 1) groups.push({ name: this.tr('approvalTarget'),
          values: targets.map(t => option(t, labels[t], t === range.target, () => { range.target = t })) });
        if (scopes.length > 1) groups.push({ name: this.tr('approvalScope'),
          values: scopes.map(s => option(s, labels[s], s === range.scope, () => { range.scope = s })) });
      }
      if (range.wider) for (const text of [range.hint, ...range.directories]) add(text, 'warning');
    }

    // Page only the description. Keep both decisions reachable on every page.
    const gap = maximum >= 11 ? 1 : 0;
    const fixed = 3 + 2 * gap + separate + groups.length;
    const height = Math.min(maximum, fixed + body.length);
    const area = { x: Math.floor((frame.columns - width) / 2), y: Math.floor((frame.rows - height) / 2), width, height };
    view.bounds = area;
    view.clear(area);
    view.box(area, '', 'muted');
    const x = area.x + pad;
    const last = area.y + height - 2;
    const y = area.y + 1 + gap;
    const page = view.page('approval-body', { x, y, width: inner, height: Math.max(1, height - fixed) }, body.length, 0, this.pages,
      ' ' + this.tr(kind === 'once' ? 'approvalOnceRequired' : 'approvalRequired') + ' ', undefined, area.y);
    for (let n = page.start; n < page.end; n++) {
      const row = itemAt(body, n);
      view.text(x, y + n - page.start, row.text, inner, row.tone);
    }
    if (range) {
      const size = Math.min(measure(summary), separate ? inner : inner - yes - no - 2);
      if (size > 0) view.control(x, last - separate, size, {
        id: 'range', label: summary, tone: range.wider ? 'warning' : 'info', close: false, disabled: !editable || maximum < 7,
        use: () => { this.settings = !this.settings; this.pages.v = 0 },
      }, view.fit(summary, size));
    }
    for (const [index, { name, values }] of groups.entries()) {
      const row = last - separate - groups.length + index;
      const offset = inner >= 36 ? measure(name) + 3 : 0;
      if (offset) view.text(x, row, name, offset, 'muted');
      const space = Math.floor((inner - offset) / values.length);
      let left = offset;
      for (const [i, opt] of values.entries()) {
        const size = Math.min(measure(opt.label), i === values.length - 1 ? inner - left : space - 1);
        view.control(x + left, row, size, opt, view.fit(opt.label, size));
        left += size + (inner < 36 ? 1 : 3);
      }
    }
    const right = x + inner;
    const action = (id: string, label: string, column: number, size: number, tone: Tone) => {
      const button = measure(label) + 4 <= size ? '[ ' + label + ' ]' : view.fit(label, size);
      view.control(column, last, size, { id, label, tone, use: () => this.resolve(id === 'allow') }, button);
    };
    action('deny', deny, right - yes - no - 1, no, 'normal');
    action('allow', allow, right - yes, yes, kind === 'stop' ? 'danger' : 'accent');
    view.finish(undefined, active);
  }
}
