import { tty } from '@mokrew/contracts/tui';
import type { TuiFramework } from '@mokrew/contracts/tui';
import type { Wiring } from '@mokrew/growth';
import { Surface } from './surface.js';

export function start(wiring: Wiring): TuiFramework & { close(): void } {
  const host = wiring.use(tty);
  let current: Surface | undefined;
  return {
    createSurface() {
      if (current) throw new Error('本地 TUI 已在运行');
      current = new Surface(host.open(), () => { current = undefined });
      return current;
    },
    close() { current?.close() },
  };
}

export function release(instance: ReturnType<typeof start>): void { instance.close() }
