import { Agent } from './agent.js';
import { ContextBuilder } from './context.js';
import { resources, modelRequests, toolkit, workspace } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import { fileURLToPath } from 'node:url';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring): Agent {
  const files = wiring.use({ ...file, operations: ['readFileSync'] });
  const guidance = (language: string) => files.readFileSync(fileURLToPath(new URL(`../assets/context.${language}.md`, import.meta.url)), 'utf8').trim();
  const context = new ContextBuilder(wiring.use(resources), { 'en-US': guidance('en-US'), 'zh-CN': guidance('zh-CN') },
    wiring.use(workspace).workspace);
  return new Agent(context, wiring.use(modelRequests), wiring.use(toolkit));
}
