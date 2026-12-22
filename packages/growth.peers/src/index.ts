import { Peers, peerOperations } from './peers.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { growthExports, session } from '@mokrew/contracts/domain';
import { credential, net } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { PeerContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store, version, tree }: PeerContext) {
  const owner = new Peers(store, { stagePeer: tree.stagePeer.bind(tree) }, () => ({ tree: tree.seed.tree, boot: tree.seed.incarnation }), {
    status: async () => ({ tree: tree.seed.tree, version, state: 'ready' }),
    sessions: async () => wiring.use(session).tree().map(({ id, name, parentId, status }) => ({ id, name, parentId, status })),
  }, wiring.use(credential), wiring.use(net), wiring.use(growthExports));
  return Object.assign(owner, operationsFor(owner, peerOperations));
}
export function release(owner: Peers) { return owner.close() }
