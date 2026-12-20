// Status only describes the latest committed AST. Multiple invalidations
// during a read need one more read, never a queue of intermediate previews.
// A disk change also requires a source check and must survive ordinary updates.
export function documentRefresh(
  ready: (checkSource: boolean) => boolean,
  read: (checkSource: boolean) => Promise<void>,
  schedule: (run: () => Promise<void>) => void,
) {
  let pending: 'status' | 'source' | undefined;
  let checking = false;

  async function resume(): Promise<void> {
    if (checking || !pending || !ready(pending === 'source')) return;
    const checkSource = pending === 'source';
    pending = undefined;
    checking = true;
    try {
      await read(checkSource);
    } finally {
      checking = false;
      // A renderer or an active input can still own the view. In that case
      // resume() leaves the request parked until that owner releases it.
      if (pending) schedule(resume);
    }
  }

  function request(checkSource = false): Promise<void> {
    if (checkSource) pending = 'source';
    else pending ??= 'status';
    return resume();
  }
  return { request, resume };
}
