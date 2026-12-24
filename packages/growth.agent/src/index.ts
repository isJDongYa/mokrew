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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { Agent } from './agent.js';
import { ContextBuilder } from './context.js';
import { dynamicTools, modelRequests, promptRenderer, resources, toolkit, workspace } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';

export function start(wiring: Wiring, { version }: GrowthContext): Agent {
  const { renderPrompt } = wiring.use(promptRenderer);
  const { workspace: readWorkspace } = wiring.use(workspace);
  const context = new ContextBuilder(wiring.use(resources), ({ id, template, promptLanguage, systemPrompt, workspaceId }) =>
    renderPrompt(omitUndefined({ id, template, promptLanguage, systemPrompt }), workspaceId ? readWorkspace(workspaceId) : undefined, version));
  return new Agent(context, wiring.use(modelRequests), wiring.use(toolkit), wiring.use(dynamicTools));
}
