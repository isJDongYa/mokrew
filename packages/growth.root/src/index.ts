import { entry } from '@mokrew/contracts/domain';
import { server } from '@mokrew/contracts/server';
import type { ServerOptions, ServerPlatform } from '@mokrew/contracts/server';
import { definition } from '@mokrew/growth/module';
import type { RootContext } from '@mokrew/growth/module';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring, { installed, ...context }: RootContext) {
  for (const candidate of installed) {
    if (candidate.declaration.id !== wiring.declaration.id) context.tree.register(definition(candidate, context));
  }
  return {
    ...wiring.use(entry),
    listen: (options: ServerOptions | undefined, platform: ServerPlatform) => wiring.use(server).listen(options, platform),
  };
}
