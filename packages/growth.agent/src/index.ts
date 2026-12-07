import { Agent } from './agent.js';
import { ContextBuilder } from './context.js';
import { modelRequests, promptGuidance, resources, toolkit, workspace } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring): Agent {
  const { runtimeGuidance } = wiring.use(promptGuidance);
  const context = new ContextBuilder(wiring.use(resources), { 'en-US': runtimeGuidance('en-US'), 'zh-CN': runtimeGuidance('zh-CN') },
    wiring.use(workspace).workspace);
  return new Agent(context, wiring.use(modelRequests), wiring.use(toolkit));
}
