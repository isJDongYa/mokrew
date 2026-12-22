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
