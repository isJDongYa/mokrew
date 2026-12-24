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
export type PptxModificationVerifier =
  | Readonly<{ kind: 'passwordless' }>
  | Readonly<{ kind: 'unsupported' }>
  | Readonly<{ kind: 'hash'; algorithm: string; hash: string; salt: string; spins: number }>;
