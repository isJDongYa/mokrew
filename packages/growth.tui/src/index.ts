import { client } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) { return wiring.use(client) }
