import { stringValue, type Fields } from '@mokrew/contracts/field-values';

type Read = (fields: Fields, signal?: AbortSignal) => Promise<{ content: Fields }>;
const view = 'presentation-import-source';

// A source is local to one dialog or to one refresh of its preview.
// All images and comparison pages must come from that same immutable snapshot.
export async function readSlideSource(read: Read, dataBase64: string, options: Fields, owner: AbortSignal) {
  owner.throwIfAborted();
  const { content } = await read({ ...options, view, dataBase64 }, owner);
  const sourceToken = stringValue(content.sourceToken);
  if (!sourceToken) throw new Error('Missing presentation preview source');
  const lifetime = new AbortController();
  const signal = AbortSignal.any([lifetime.signal, owner]);
  const release = () => {
    if (lifetime.signal.aborted) return;
    owner.removeEventListener('abort', release);
    lifetime.abort();
    void read({ view, sourceToken, release: true }).catch(() => {});
  };
  // The caller can disappear while a completed response is being delivered.
  if (owner.aborted) release();
  owner.throwIfAborted();
  owner.addEventListener('abort', release, { once: true });
  async function query(fields: Fields, child?: AbortSignal) {
    const active = child ? AbortSignal.any([signal, child]) : signal;
    active.throwIfAborted();
    const result = await read({ ...fields, view, sourceToken }, active);
    active.throwIfAborted();
    return result.content;
  }
  return {
    content, release,
    resource: (child: AbortSignal) => async (resource: string) => {
      const asset = await query({ resource }, child);
      return { mime: stringValue(asset.mime), base64: stringValue(asset.base64) };
    },
    compare: (offset: number, snapshot: unknown, baselineSnapshot: unknown) =>
      query({ reviewComparison: true, offset, snapshot, baselineSnapshot }),
  };
}
