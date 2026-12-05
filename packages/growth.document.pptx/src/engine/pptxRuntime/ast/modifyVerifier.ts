export type PptxModificationVerifier =
  | Readonly<{ kind: 'passwordless' }>
  | Readonly<{ kind: 'unsupported' }>
  | Readonly<{ kind: 'hash'; algorithm: string; hash: string; salt: string; spins: number }>;
