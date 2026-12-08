import { client } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) {
  const entry = wiring.use(client);
  return { ...entry, dispatch: (action: string, args?: unknown, signal?: AbortSignal) => entry.dispatch(action, args, signal, 'desktop') };
}
