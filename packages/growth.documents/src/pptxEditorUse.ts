import type { State } from '@mokrew/contracts/schema';

// A shared local editor can be visible in different windows and workspaces.
// Separate ownership from document history. A caller without a client id
// may be a legacy window, so its live entry must stay resident.
interface Users { clients: Set<string>; busy: number; unknown: boolean; idle?: () => void }
export class PptxEditorUse {
  private readonly users = new Map<string, Users>();
  private readonly opening = new Map<string, { path: string; controller: AbortController }>();

  // Only a new local editor request owns its parse. Once it resolves, an
  // already shared session must never be torn down by a late cancellation.
  async open(path: string, client: unknown, signal: AbortSignal, run: (signal: AbortSignal) => Promise<void>) {
    if (typeof client !== 'string' || !/^[0-9a-f-]{36}$/iu.test(client) || this.opening.has(client)) {
      return run(signal);
    }
    const controller = new AbortController();
    this.opening.set(client, { path, controller });
    try { await run(AbortSignal.any([signal, controller.signal])) }
    finally { this.opening.delete(client) }
  }

  cancel(path: string, client: unknown) {
    const request = typeof client === 'string' ? this.opening.get(client) : undefined;
    if (!request || request.path !== path || request.controller.signal.aborted) return { cancelled: false };
    request.controller.abort();
    return { cancelled: true };
  }

  attach(id: string, client: unknown) {
    const users: Users = this.users.get(id) ?? { clients: new Set<string>(), busy: 0, unknown: false };
    if (typeof client === 'string' && /^[0-9a-f-]{36}$/iu.test(client)) users.clients.add(client);
    else users.unknown = true;
    // A newly opened window supersedes the previous close request.
    delete users.idle;
    this.users.set(id, users);
  }

  hold(args: Record<string, unknown>, run: () => unknown) {
    const primary = typeof args.id === 'string' ? this.users.get(args.id) : undefined;
    const assembly = args.copy === 'pptx-assembly' && Array.isArray(args.sources) ? args.sources : undefined;
    if (!primary && !assembly) return run();
    const held = new Set<Users>();
    if (primary) held.add(primary);
    for (const source of assembly ?? []) {
      const user = source && typeof source.id === 'string' && this.users.get(source.id);
      if (user) held.add(user);
    }
    for (const user of held) user.busy++;
    const release = () => {
      for (const user of held) {
        if (--user.busy || !user.idle) continue;
        const idle = user.idle;
        delete user.idle;
        idle();
      }
    };
    try {
      const value = run();
      if (value instanceof Promise) return value.finally(release);
      release();
      return value;
    } catch (error) {
      release();
      throw error;
    }
  }

  detach(id: string, client: unknown, whenIdle?: () => void) {
    const users = this.users.get(id);
    if (!users || typeof client !== 'string' || !users.clients.delete(client)) return false;
    if (users.unknown || users.clients.size) return false;
    if (!users.busy) return true;
    users.idle = whenIdle;
    return false;
  }

  forget(id: string) {
    const users = this.users.get(id);
    if (users) delete users.idle;
    this.users.delete(id);
  }
  clear() {
    for (const { controller } of this.opening.values()) controller.abort();
    this.opening.clear();
    for (const users of this.users.values()) delete users.idle;
    this.users.clear();
  }
}

export function hasPresentationReferences(state: State, id: string) {
  for (const entry of state.workbench ?? []) {
    if (entry.kind !== 'editors' && entry.kind !== 'composer') continue;
    const view = entry.value as { files?: unknown; references?: unknown } | null;
    const rows = entry.kind === 'editors' ? view?.files : view?.references;
    if (rows == null) continue;
    if (!Array.isArray(rows) || rows.some(row => row?.resource === id || row?.documentId === id)) return true;
  }
  return state.sessions.some(session => session.turns.some(turn =>
    [turn.input, ...turn.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : [])]
      .some(input => input.references.some(item => item.kind === 'document' && item.documentId === id))));
}
