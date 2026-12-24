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
import { isPdfCommandKind, pdfCommandChecks } from '@mokrew/document/pdf/document/pdfCommandInputs';
import type { Pdf2DocumentEditCommand as Command } from '../pdfTypes.js';
export { isCommandObject } from '@mokrew/document/pdf/document/pdfCommandInputs';

// Keep the shared decoder exhaustive and check its payloads against the engine.
type Check<T> = (value: unknown) => value is T;
type Payload<T> = T extends Command ? Omit<T, 'kind'> : never;
type CommandChecks = { [K in Command['kind']]: Check<Payload<Extract<Command, { kind: K }>>> };

const checks: CommandChecks = pdfCommandChecks;

export function isPdfCommand(input: { kind: string }): input is Command {
  return isPdfCommandKind(input.kind) && checks[input.kind](input);
}
