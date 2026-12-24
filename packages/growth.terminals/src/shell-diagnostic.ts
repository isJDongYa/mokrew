import { optionalField } from '@mokrew/contracts/field-values';
import { errorText, type CommandDiagnostic } from '@mokrew/contracts/schema';

export class ShellIssue extends Error {
  constructor(readonly kind: CommandDiagnostic['kind'], message: string, readonly line?: number) {
    super(message);
  }
}

export function diagnostic(error: unknown, line?: number): CommandDiagnostic {
  if (error instanceof ShellIssue) return { kind: error.kind, message: error.message, ...optionalField('line', error.line ?? line) };
  return { kind: 'unsupported', message: errorText(error), ...(line !== undefined && { line }) };
}
