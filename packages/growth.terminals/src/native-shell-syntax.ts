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
import type { CommandDiagnostic } from '@mokrew/contracts/schema';

export interface NativeCall {
  words: (string | null)[];
  line: number;
  start: number;
  headEnd: number;
  end: number;
}

export interface NativeShellSyntax {
  calls: NativeCall[];
  writes: { path: string | null; line: number }[];
  checkedStructure: boolean;
  singleCommand: boolean;
  uncertainty?: CommandDiagnostic;
  unsupported?: CommandDiagnostic;
}
