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
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Source = { id: string; revision: number; astRevision?: number; name: string };

export type OutputHost = {
  app: Workbench;
  lifetime: AbortSignal;
  readonly document?: Source | undefined;
  readonly signal?: AbortSignal | undefined;
  readonly snapshot: Fields;
  readonly pending: Promise<unknown>;
};

export function captureDocumentRevision(host: Pick<OutputHost,'document'|'lifetime'|'signal'>, changed: string) {
  const { document, signal, lifetime } = host;
  if (!document || !signal) throw new DOMException('Document closed', 'AbortError');
  const { id, revision, astRevision } = document;
  const live = AbortSignal.any([lifetime, signal]);
  function matches(value: { id: string; revision: number; astRevision?: number }) {
    return value.id === id && value.revision === revision &&
      (astRevision === undefined || value.astRevision === undefined || value.astRevision === astRevision);
  }
  function check(result?: { id: string; revision: number; astRevision?: number }) {
    live.throwIfAborted();
    const current = host.document;
    if (!current || !matches(current) || (result && !matches(result))) throw new Error(changed);
  }
  check();
  return { id, revision, astRevision, signal: live, check };
}
