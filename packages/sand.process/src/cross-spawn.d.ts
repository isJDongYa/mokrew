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
// cross-spawn 7 exposes the Node child_process.spawn overloads without bundled declarations.
declare module 'cross-spawn' {
  import { spawn } from 'node:child_process';
  export = spawn;
}
