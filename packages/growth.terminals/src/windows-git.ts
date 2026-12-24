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
import { win32 } from 'node:path';

export function windowsGitRoots(env: NodeJS.ProcessEnv = process.env): string[] {
  const programs = [env.ProgramFiles, env.ProgramW6432, env['ProgramFiles(x86)'],
    env.LOCALAPPDATA && win32.join(env.LOCALAPPDATA, 'Programs')];
  const roots = programs.filter((path): path is string => Boolean(path && win32.isAbsolute(path)))
    .map(path => win32.join(path, 'Git'));
  return [...new Set(roots)];
}
