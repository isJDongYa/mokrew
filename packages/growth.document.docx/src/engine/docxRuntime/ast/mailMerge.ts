type Key = { column: number; tag: string };
type Digest = { hash: number };
export type WordRecipientRule = { active: boolean } & (Key | Digest);
export type WordRecipientProblem = 'ambiguous' | 'unresolved' | 'invalid-target' | 'invalid-part';
export type MergeMappings = Record<string, string>;
export type HeaderProblem = { field: number; column: number; reason: 'missing-column' | 'different-name' };
export type WordMailMergeSource = { kind: 'missing' | 'external' | 'unsupported'; sourceName: string } | {
  headerProblems?: HeaderProblem[];
  kind: 'table'; sourceName: string; partPath: string; columns: string[]; records: string[][]; mappings: MergeMappings; recipientProblem?: WordRecipientProblem; recipientRules?: WordRecipientRule[]; excludedRecords?: number[];
};
