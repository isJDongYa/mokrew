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
