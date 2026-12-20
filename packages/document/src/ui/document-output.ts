import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Source = { id: string; revision: number; astRevision?: number; name: string };

export type OutputHost = {
  app: Workbench;
  lifetime: AbortSignal;
  readonly document?: Source;
  readonly signal?: AbortSignal;
  readonly snapshot: Fields;
  readonly pending: Promise<unknown>;
};

export function captureOutput(host: Pick<OutputHost,'document'|'lifetime'|'signal'>, changed: string) {
  const { document, signal, lifetime } = host;
  if (!document || !signal) throw new DOMException('Document closed', 'AbortError');
  const { id, revision, astRevision } = document;
  const live = AbortSignal.any([lifetime, signal]);
  function check(result?: { id: string; revision: number }) {
    live.throwIfAborted();
    const current = host.document;
    if (!current || current.id !== id || current.revision !== revision ||
        (result && (result.id !== id || result.revision !== revision))) throw new Error(changed);
  }
  check();
  return { id, revision, astRevision, signal: live, check };
}
