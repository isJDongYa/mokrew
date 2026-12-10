import { readFileSync } from 'node:fs';
import type { GoalCheckResult, Input, Session, Turn } from '@mokrew/contracts/schema';
import { inlineToolResultBytes, optionalString } from '@mokrew/contracts/schema';
import type { ToolAvailability } from '@mokrew/contracts/tool';
import { tool } from '@mokrew/contracts/tool';
import type { Sessions } from './sessions.js';

const prompts = {
  'zh-CN': readFileSync(new URL('../assets/goal-check.zh-CN.md', import.meta.url), 'utf8'),
  'en-US': readFileSync(new URL('../assets/goal-check.en.md', import.meta.url), 'utf8'),
};

export function goalPrompt(session: Session): string { return prompts[session.promptLanguage ?? 'zh-CN'] }

export function goalCheckMessage(session: Session, turn: Turn, objective: string): string {
  const english = session.promptLanguage === 'en-US';
  const workspace = session.workspaceId ? '' : english ? '\nThis session has no workspace directory.' : '\n此会话没有工作区目录。';
  return english
    ? `Verify the following objective for parent turn ${turn.id}. Use goal_read_parent_turns to inspect it.\n\n${objective}${workspace}`
    : `请核验以下目标在主会话轮次 ${turn.id} 结束后的完成情况。用 goal_read_parent_turns 查看该轮。\n\n${objective}${workspace}`;
}

export function goalContinuation(session: Session, objective: string, gaps: string[]): string {
  const english = session.promptLanguage === 'en-US';
  return [english ? 'Continue working toward the goal' : '继续完成目标', objective,
    gaps.length ? [english ? 'Remaining gaps' : '尚需补齐', ...gaps.map(gap => '- ' + gap)].join('\n') : '',
    english ? 'Keep the scope and commitments the user last approved.' : '沿用用户最后确认的范围和承诺。']
    .filter(Boolean).join('\n\n');
}

export function goalInput(id: string, text: string, source: Input['source'], entry?: Input['entry']): Input {
  return { requestId: id, text, prompt: text, source, entry, references: [], at: new Date().toISOString() };
}

function verdict(args: Record<string, unknown>): GoalCheckResult {
  const { outcome, evidence, gaps, notes } = args;
  if (outcome !== 'complete' && outcome !== 'continue' && outcome !== 'blocked') throw new Error('目标检查结论无效');
  const items = (value: unknown, label: string): string[] => {
    if (!Array.isArray(value) || value.length > 8 || value.some(item => typeof item !== 'string' || !item.trim() || item.length > 400)) {
      throw new Error(label + '必须是最多八条非空的短文本');
    }
    return value.map(item => item.trim());
  };
  const result: GoalCheckResult = { outcome, evidence: items(evidence ?? [], '证据'), gaps: items(gaps ?? [], '差距'),
    ...(notes === undefined ? {} : { notes: items(notes, '备注') }) };
  if (outcome === 'complete' && !result.evidence.length) throw new Error('已完成需要至少一条可复查的证据');
  if (outcome === 'complete' && result.gaps.length) throw new Error('已完成的差距须为空。可将不影响结果的观察写入备注');
  if (outcome === 'continue' && !result.gaps.length) throw new Error('续跑需要具体说明主会话可以补做的事项');
  if (outcome === 'blocked' && !result.gaps.length) throw new Error('等待需要说明所需的用户决定或外部条件');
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
    const turn = parent.turns[index]!;
    const summary = { turnId: turn.id, previousTurnId: parent.turns[index - 1]?.id, status: turn.status,
      input: { text: turn.input.text, references: turn.input.references, source: turn.input.source.kind },
      steps: turn.steps.map(step => step.kind === 'supplement'
        ? { text: step.input.text, references: step.input.references, source: step.input.source.kind }
        : { text: step.text, tools: step.tools.map(call => ({ name: call.name, input: call.input, result: call.result })) }) };
    return { ok: true, text: JSON.stringify(summary, null, 2) };
  } }), true), enabled });
  owner.toolkit.register({ ...tool('goal_check_result', '提交最终检查结论。complete 需要证据，continue 需要可补做的差距，blocked 需要等待条件。', {
    outcome: { type: 'string', enum: ['complete', 'continue', 'blocked'] },
    evidence: { ...items, description: '能复查的证据，例如文件路径、节点、单元格或日志。' },
    gaps: { ...items, description: '必须解决的差距或等待条件。complete 时省略。' },
    notes: { ...items, description: '不会影响最终判定的观察。此字段不触发续跑。' },
  }, ['outcome'], args => {
    const value = verdict(args);
    return { canRetry: true, execute: () => ({ ok: true, text: value.outcome, value }) };
  }, true), enabled });
}
