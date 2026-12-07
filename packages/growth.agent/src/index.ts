import { Agent } from './agent.js';
import { ContextBuilder } from './context.js';
import { resources, modelRequests, toolkit, workspace } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring): Agent {
  return new Agent(new ContextBuilder(wiring.use(resources), wiring.use(workspace).workspace), wiring.use(modelRequests), wiring.use(toolkit));
}
