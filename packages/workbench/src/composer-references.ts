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
import { optionalField } from '@mokrew/contracts/field-values';
import { choice, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { fuzzyName } from '@mokrew/contracts/paths';
import type { PathSuggestions } from '@mokrew/contracts/paths';
import type { ConversationReference } from '@mokrew/contracts/references';

export interface ReferenceTrigger {
  kind: 'skill' | 'file' | 'directory' | 'directive';
  query: string;
  start: number;
  end: number;
}

export function referenceTrigger(text: string, caret: number, end = caret): ReferenceTrigger | undefined {
  if (caret !== end || caret < 0 || caret > text.length) return undefined;
  const directive = /(?:^|[\s([{])\^([a-z]*)$/iu.exec(text.slice(0, caret));
  if (directive) {
    const query = directive[1] ?? '';
    const suffix = /^[a-z]*/iu.exec(text.slice(caret))?.[0] ?? '';
    if ('goal'.startsWith((query + suffix).toLowerCase())) {
      return { kind: 'directive', query, start: caret - query.length - 1, end: caret + suffix.length };
    }
  }
  const match = /(?:^|[\s([{])(@@|@|\/)(?!@)("[^"\n]*"?|'[^'\n]*'?|[^\s"']*)$/u.exec(text.slice(0, caret));
  if (!match) return undefined;
  const [, prefix, query] = match;
  if (!prefix || query === undefined) return undefined;
  const quoted = query.startsWith('"') || query.startsWith("'");
  const quote = quoted ? query[0] : undefined;
  const rest = text.slice(caret);
  let suffix = '';
  if (quote) {
    if (!query.slice(1).endsWith(quote)) {
      const closing = rest.indexOf(quote);
      suffix = closing < 0 ? '' : rest.slice(0, closing + 1);
    }
  } else suffix = /^[^\s"']*/u.exec(rest)?.[0] ?? '';
  return { kind: prefix === '/' ? 'skill' : prefix === '@@' ? 'directory' : 'file',
    query: quote ? query.slice(1, query.endsWith(quote) && query.length > 1 ? -1 : undefined) : query,
    start: caret - prefix.length - query.length, end: caret + suffix.length };
}

interface SkillItem { id: string; name: string; description?: string }
export interface ReferenceCandidate {
  id: string;
  name: string;
  detail?: string;
  value: ConversationReference | { kind: 'directive'; directive: 'goal' };
}

export interface ReferenceContext { workspace?: string; session?: string }
type Call = (action: 'skill.list' | 'workspace.complete', input: Record<string, unknown>, signal: AbortSignal) => Promise<unknown>;

const readSkills = reader(list(shape<SkillItem>({ id: text, name: text, description: optional(text) })), 'skill list');
const readPaths = reader(shape<PathSuggestions>({
  scope: choice('workspace', 'global'), limited: optional(flag),
  entries: list(shape({
    name: text, path: text, kind: choice('directory', 'file'), detail: text, workspaceId: optional(text),
  })),
}), 'workspace suggestions');
type Scope = 'workspace' | 'global';
interface Source {
  text: string;
  caret: number;
  context: ReferenceContext;
  trigger: ReferenceTrigger;
}

function skillsFor(skills: SkillItem[], query: string): ReferenceCandidate[] {
  const filter = /^(?:skill|技能)$/iu.test(query) ? '' : query;
  return skills.flatMap(skill => {
    const scores = [fuzzyName(skill.name, filter), fuzzyName(skill.id, filter),
      skill.description && fuzzyName(skill.description, filter)].filter((score): score is number => typeof score === 'number');
    if (!scores.length) return [];
    return [{ skill, score: Math.min(...scores) }];
  }).sort((a, b) => a.score - b.score || a.skill.name.localeCompare(b.skill.name)).slice(0, 80)
    .map(({ skill }) => ({ id: skill.id, name: skill.name, ...optionalField('detail', skill.description),
      value: { kind: 'skill', id: skill.id, name: skill.name } }));
}

export class ComposerReferences {
  private source: Source | undefined;
  private group = '';
  private key = '';
  private scope: Scope = 'workspace';
  private request?: AbortController;
  private timer?: ReturnType<typeof setTimeout>;
  private dismissed = '';
  items: ReferenceCandidate[] = [];
  selection = 0;
  pending = false;
  limited = false;
  error = false;
  shownScope: Scope = 'workspace';

  constructor(private readonly call: Call, private readonly changed: () => void) {}

  get trigger(): ReferenceTrigger | undefined { return this.source?.trigger }
  get canSwitchScope(): boolean {
    const value = this.trigger;
    return !!value && (value.kind === 'file' || value.kind === 'directory') && !/^(?:[\\/]|~(?:[\\/]|$)|[a-z]:[\\/])/iu.test(value.query);
  }

  update(text: string, caret: number, end: number, context: ReferenceContext): void {
    const trigger = referenceTrigger(text, caret, end);
    if (!trigger) { if (this.source || this.key) this.close(); return }
    const group = JSON.stringify([context, trigger.start, trigger.kind]);
    const key = JSON.stringify([group, trigger.query]);
    if (key === this.dismissed) return;
    if (key === this.key) { this.source = { text, caret, context, trigger }; return }
    if (group !== this.group) this.scope = 'workspace';
    this.group = group;
    this.key = key;
    this.source = { text, caret, context, trigger };
    this.fetch(80);
  }

  toggleScope(): void {
    if (!this.canSwitchScope) return;
    this.scope = this.shownScope === 'global' ? 'workspace' : 'global';
    this.fetch(0);
  }

  move(delta: number): void {
    this.select(this.selection + delta);
  }
  select(index: number): void {
    this.selection = Math.max(0, Math.min(this.items.length - 1, index));
    this.changed();
  }

  take(item = this.items[this.selection]): { text: string; caret: number; reference: ReferenceCandidate['value'] } | undefined {
    if (!this.source || !item || !this.items.includes(item)) return undefined;
    const { text, trigger } = this.source;
    const before = text.slice(0, trigger.start);
    let after = text.slice(trigger.end);
    if (/[ \t]$/u.test(before) && /^[ \t]/u.test(after)) after = after.slice(1);
    this.close(item.value.kind !== 'directive');
    return { text: before + after, caret: before.length, reference: item.value };
  }

  close(suppress = false): void {
    this.request?.abort();
    clearTimeout(this.timer);
    if (!this.source && !this.key) return;
    this.dismissed = suppress ? this.key : '';
    this.source = undefined;
    this.group = this.key = '';
    this.pending = this.limited = this.error = false;
    this.items = [];
    this.changed();
  }

  private fetch(wait: number): void {
    if (!this.source) return;
    const { trigger, context } = this.source;
    clearTimeout(this.timer);
    this.request?.abort();
    if (trigger.kind === 'directive') {
      this.items = [{ id: 'goal', name: '^goal', value: { kind: 'directive', directive: 'goal' } }];
      this.selection = 0;
      this.pending = this.limited = this.error = false;
      this.changed();
      return;
    }
    const request = new AbortController();
    this.request = request;
    this.shownScope = this.scope;
    this.pending = true;
    this.limited = this.error = false;
    this.items = [];
    this.selection = 0;
    this.changed();
    this.timer = setTimeout(() => { void this.load(trigger, context, request.signal) }, wait);
  }

  private async load(trigger: ReferenceTrigger, context: ReferenceContext, signal: AbortSignal): Promise<void> {
    try {
      if (trigger.kind === 'skill') {
        const skills = readSkills(await this.call('skill.list', {}, signal));
        if (signal.aborted) return;
        this.items = skillsFor(skills, trigger.query);
      } else if (trigger.kind !== 'directive') {
        const result = readPaths(await this.call('workspace.complete', { ...context, kind: trigger.kind,
          query: trigger.query, scope: this.scope }, signal));
        if (signal.aborted) return;
        this.shownScope = result.scope;
        this.limited = Boolean(result.limited);
        this.items = result.entries.map(({ name, path, kind, detail, workspaceId }) => ({
          id: path, name, detail, value: { kind, name, path, ...(workspaceId !== undefined && { workspaceId }) },
        }));
      }
    } catch {
      if (signal.aborted) return;
      this.error = true;
    }
    if (signal.aborted) return;
    this.pending = false;
    this.changed();
  }
}
