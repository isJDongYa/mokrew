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
import { entry } from '@mokrew/contracts/domain';
import { server } from '@mokrew/contracts/server';
import type { ServerOptions, ServerPlatform } from '@mokrew/contracts/server';
import type { RootContext } from '@mokrew/growth/module';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring, { install }: RootContext) {
  install();
  return {
    ...wiring.use(entry),
    listen: (options: ServerOptions | undefined, platform: ServerPlatform) => wiring.use(server).listen(options, platform),
  };
}
