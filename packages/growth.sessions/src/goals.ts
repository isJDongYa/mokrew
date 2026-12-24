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
import { itemAt, isList, object } from '@mokrew/contracts/field-values';
import { readFileSync } from 'node:fs';
import type { GoalCheckResult, Input, Session, SkippedGoalItem, Turn } from '@mokrew/contracts/schema';
import { inlineToolResultBytes, optionalString } from '@mokrew/contracts/schema';
import type { ToolAvailability } from '@mokrew/contracts/tool';
import { tool } from '@mokrew/contracts/tool';
import type { Sessions } from './sessions.js';

const prompts = {
  'zh-CN': readFileSync(new URL('../assets/goal-check.zh-CN.md', import.meta.url), 'utf8'),
  'en-US': readFileSync(new URL('../assets/goal-check.en.md', import.meta.url), 'utf8'),
};

export function goalPrompt(session: Session): string { return prompts[session.promptLanguage ?? 'zh-CN'] }

function skippedContext(session: Session): string {
  const skipped = session.goal?.skipped;
  if (!skipped?.length) return '';
  const label = session.promptLanguage === 'en-US'
    ? 'Already skipped. Leave these out of remaining work and do not retry them.'
    : '已跳过的事项，不再重试，也不要把它们列入待办。';
  return [label, ...skipped.map(({ item, reason }) => '- ' + item + ' · ' + reason)].join('\n');
}

export function goalCheckMessage(session: Session, turn: Turn, goal: string): string {
  const english = session.promptLanguage === 'en-US';
  const revision = session.goal?.revision ? (english ? 'The goal was edited. Verify only the current objective below.'
    : '目标已编辑。以以下最新目标为准，历史要求仅供参考。') : '';
  const objective = [revision, goal, skippedContext(session)].filter(Boolean).join('\n\n');
  const workspace = session.workspaceId ? '' : english ? '\nThis session has no workspace directory.' : '\n此会话没有工作区目录。';
  return english
    ? `Verify the following objective for parent turn ${turn.id}. Use goal_read_parent_turns to inspect it.\n\n${objective}${workspace}`
    : `请核验以下目标在主会话轮次 ${turn.id} 结束后的完成情况。用 goal_read_parent_turns 查看该轮。\n\n${objective}${workspace}`;
}

export function goalContinuation(session: Session, objective: string, gaps: string[]): string {
  const english = session.promptLanguage === 'en-US';
  return [english ? 'Continue working toward the goal' : '继续完成目标', objective,
    skippedContext(session),
    gaps.length ? [english ? 'Remaining gaps' : '尚需补齐', ...gaps.map(gap => '- ' + gap)].join('\n') : '',
    english ? 'Stay within scope. Use reasonable, reversible defaults for ambiguity. Skip only demonstrably impossible parts and finish every feasible item.'
      : '在已有授权内继续。偏好不明时按上下文作合理、可逆的选择。逐项完成能做的工作，确实无法实现的部分说明原因后跳过。']
    .filter(Boolean).join('\n\n');
}

export function goalInput(id: string, text: string, source: Input['source'], entry?: Input['entry']): Input {
  return { requestId: id, text, prompt: text, source, ...(entry !== undefined && { entry }), references: [], at: new Date().toISOString() };
}

function shortText(value: unknown): value is string {
  return typeof value==='string' && value.trim()!=='' && value.length<=400;
}

function skippedItems(value: unknown): SkippedGoalItem[] {
  if (value === undefined) return [];
  if (!isList(value) || value.length > 8) throw new Error('每次最多提交八项无法完成的事项');
  return value.map(entry => {
    const { item, reason, evidence } = object(entry);
    if (!shortText(item)||!shortText(reason)||!shortText(evidence)) {
      throw new Error('跳过事项需要具体要求、无法替代的原因和可复查的事实');
    }
    return { item: item.trim(), reason: reason.trim(), evidence: evidence.trim() };
  });
}

function itemKey(text: string) { return text.trim().replace(/\s+/gu, ' ').replace(/[。.!！]+$/u, '') }

export function mergeSkipped(previous: SkippedGoalItem[] = [], added: SkippedGoalItem[] = []): SkippedGoalItem[] {
  const entries = new Map(previous.map(entry => [itemKey(entry.item), entry]));
  for (const entry of added) entries.set(itemKey(entry.item), entry);
  return [...entries.values()];
}

function verdict(args: Record<string, unknown>, checker: Session, parent: Session): GoalCheckResult {
  const { outcome, evidence, gaps, notes } = args;
  if (outcome !== 'complete' && outcome !== 'partial' && outcome !== 'continue' && outcome !== 'blocked') throw new Error('目标检查结论无效');
  const items = (value: unknown, label: string): string[] => {
    if (!isList(value) || value.length > 8 || !value.every(shortText)) {
      throw new Error(label + '必须是最多八条非空的短文本');
    }
    return value.map(item => item.trim());
  };
  const result: GoalCheckResult = { outcome, evidence: items(evidence ?? [], '证据'), gaps: items(gaps ?? [], '差距'),
    ...(notes === undefined ? {} : { notes: items(notes, '备注') }) };
  const added = skippedItems(args.skipped);
  if (added.length) {
    const turn = checker.turns.find(item => item.id === checker.activeTurnId);
    const inspected = turn?.steps.some(step => step.kind === 'assistant' && step.tools.some(call =>
      call.name === 'goal_read_parent_turns' && call.result?.ok && (!call.input.turnId || call.input.turnId === turn.input.source.turnId)));
    if (!inspected) throw new Error('请先用 goal_read_parent_turns 核实本轮情况，再判断哪些事项确实无法完成');
    result.skipped = mergeSkipped([], added);
  }
  const skipped = mergeSkipped(parent.goal?.skipped, added);
  const excluded = new Set(skipped.map(entry => itemKey(entry.item)));
  result.gaps = result.gaps.filter(gap => !excluded.has(itemKey(gap)));
  // Concrete work takes priority over a proposed terminal verdict. A bare request for a
  // decision provides no evidence that even one requirement is impossible.
  if (outcome === 'blocked' && !skipped.length) {
    result.outcome = 'continue';
    result.gaps = [checker.promptLanguage === 'en-US' ? 'Verify remaining requirements using reasonable defaults.' : '按现有要求继续核实剩余事项。'];
  } else if (result.gaps.length) {
    result.outcome = 'continue';
  } else if (outcome === 'continue' && !skipped.length) {
    throw new Error('续跑需要具体说明主会话可以补做的事项');
  } else if (result.evidence.length) {
    result.outcome = skipped.length ? 'partial' : 'complete';
  } else if (skipped.length) {
    const delivered = parent.turns.findLast(turn => turn.goalId === parent.goal?.id &&
      (turn.goalCheck?.goalRevision ?? 0) === (parent.goal?.revision ?? 0) && turn.goalCheck?.result?.evidence.length);
    result.evidence = delivered?.goalCheck?.result?.evidence ?? [];
    result.outcome = result.evidence.length ? 'partial' : 'blocked';
  } else {
    throw new Error('请提供已完成事项的证据、主会话仍能推进的具体工作，或确实无法完成的事项及依据');
  }
  if (Buffer.byteLength(JSON.stringify(result)) > inlineToolResultBytes - 256) throw new Error('目标检查结论过长');
  return result;
}

export function installGoalTools(owner: Sessions): void {
  const text = { type: 'string' };
  const items = { type: 'array', items: text, maxItems: 8 };
  const enabled = (context?: ToolAvailability) => Boolean(context?.session?.goalChecker);
  owner.toolkit.register({ ...tool('goal_read_parent_turns', '读取绑定主会话的轮次。省略 turnId 时读取此次要核验的轮次。', {
    turnId: text,
  }, [], (args, context) => ({ canRetry: true, execute: () => {
    const check = context.session.turns.find(turn => turn.id === context.turnId);
    if (!check || check.input.source.kind !== 'goal-check' || !context.session.parentId) throw new Error('当前没有目标检查');
    const parent = owner.get(context.session.parentId);
    const last = parent.turns.findIndex(turn => turn.id === check.input.source.turnId);
    const id = optionalString(args.turnId, '轮次 ID') ?? check.input.source.turnId;
    const index = parent.turns.findIndex(turn => turn.id === id);
    if (last < 0 || index < 0 || index > last) throw new Error('该轮次不在本次核验的范围内');
    const turn = itemAt(parent.turns, index);
    const summary = { turnId: turn.id, previousTurnId: parent.turns[index - 1]?.id, status: turn.status,
      input: { text: turn.input.text, references: turn.input.references, source: turn.input.source.kind },
      steps: turn.steps.map(step => step.kind === 'supplement'
        ? { text: step.input.text, references: step.input.references, source: step.input.source.kind }
        : { text: step.text, media: step.content?.filter(b => b.type !== 'text'), tools: step.tools.map(call => ({ name: call.name, input: call.input, result: call.result })) }) };
    return { ok: true, text: JSON.stringify(summary, null, 2) };
  } }), true), enabled });
  owner.toolkit.register({ ...tool('goal_check_result', '逐项核验。仍有可做的事就 continue。全部完成用 complete，能做的已完成且有跳过项用 partial，整个目标都无法实现才用 blocked。', {
    outcome: { type: 'string', enum: ['complete', 'continue', 'partial', 'blocked'] },
    evidence: { ...items, description: '只记录已完成要求的可复查证据。' },
    gaps: { ...items, description: '仅列主会话现在能做的事。第一条简述下一步，不含已跳过的事项。' },
    skipped: { type: 'array', maxItems: 8, description: '本轮核实无法实现且没有替代方案的部分。偏好不明、想要确认都不是跳过理由。',
      items: { type: 'object', additionalProperties: false, required: ['item', 'reason', 'evidence'], properties: {
        item: { ...text, description: '无法完成的具体要求。' },
        reason: { ...text, description: '为何确实做不到且没有等效替代。' },
        evidence: { ...text, description: '已核实的事实或失败记录。' },
      } } },
    notes: { ...items, description: '不会影响最终判定的观察。此字段不触发续跑。' },
  }, ['outcome'], (args, context) => {
    const parentId = context.session.parentId;
    if (!parentId) throw new Error('找不到目标检查的主会话');
    const value = verdict(args, context.session, owner.get(parentId));
    return { canRetry: true, execute: () => ({ ok: true, text: value.outcome, value }) };
  }, true), enabled });
}
