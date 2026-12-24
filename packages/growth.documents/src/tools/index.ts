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
import { toolPublisher } from '@mokrew/contracts/domain';
import type { DocumentCatalogue } from '@mokrew/contracts/document-tools';
import type { Wiring } from '@mokrew/growth';
import { documentTools } from './contracts.js';

export function start(wiring: Wiring): DocumentCatalogue & { close(): void } {
  const toolkit = wiring.use(toolPublisher);
  let withdraw: (() => void) | undefined;
  return {
    install(handlers, formats) {
      if (withdraw) throw new Error('文档工具已经发布');
      withdraw = toolkit.publish(documentTools(handlers, formats));
    },
    close() { withdraw?.(); withdraw = undefined },
  };
}
export function release(owner: ReturnType<typeof start>) { owner.close() }
