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
import { ToolKit, toolOperations } from './toolkit.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, toolResources, context, promptEditor, skillEditor } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const editSkill = wiring.use(skillEditor).editorRoot;
  const editPrompt = wiring.use(promptEditor).editorRoot;
  const owner = new ToolKit(store, wiring.use(workspace), wiring.use(toolResources), wiring.use(file),
    (args, signal) => wiring.use(context).context(args, signal), (path, recursive) => editSkill(path, recursive) ?? editPrompt(path, recursive));
  return Object.assign(owner, operationsFor(owner, toolOperations));
}
