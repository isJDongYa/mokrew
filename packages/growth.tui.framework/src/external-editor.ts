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
export interface ExternalEditorLocation {
  line?: number;
  column?: number;
}

export interface ExternalEditorCommand {
  executable: string;
  args: string[];
  file: string;
}

export function createExternalEditorCommand(
  executable: string,
  file: string,
  location: ExternalEditorLocation = {},
): ExternalEditorCommand {
  const args: string[] = [];
  if (isVimLike(executable) && location.line !== undefined) {
    const line = Math.max(1, Math.floor(location.line));
    const column = Math.max(1, Math.floor(location.column ?? 1));
    args.push(`+/call cursor(${line},${column})`);
  } else if (location.line !== undefined) {
    const line = Math.max(1, Math.floor(location.line));
    const column = Math.max(1, Math.floor(location.column ?? 1));
    args.push(`${file}:${line}:${column}`);
    return { executable, args, file };
  }
  args.push(file);
  return { executable, args, file };
}

function isVimLike(executable: string): boolean {
  return /(^|\/)(vim|nvim|vi)$/.test(executable);
}
