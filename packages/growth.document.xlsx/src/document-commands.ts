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
import { xlsxCommands } from './engine/xlsxRuntime/ast/contract.js';

export const commands = {
  intro: '以下为 Agent 可请求的命令。使用 commandVersion=1 时选一行作为 argumentProfile 原文，另传其中所有字段的实际值。default 表示无业务字段。使用前核对 availability 和目标权限。',
  groups: xlsxCommands.filter(command => command.agent).map(({ kind, profiles }) => ({
    name: kind, items: [{ kind, profiles }],
  })),
};
