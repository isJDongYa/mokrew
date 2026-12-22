import { join } from 'node:path';
import { toolkit, resources, dynamicTools } from '@mokrew/contracts/domain';
import { file, processSand } from '@mokrew/contracts/environment-traits';
import { operationsFor } from '@mokrew/contracts/operations';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
import { ComputerUse, computerOperations } from './computer.js';
import { NativeComputer } from './native.js';

export function start(wiring: Wiring, { store }: StorageContext) {
  const driver = new NativeComputer(join(store.paths.tmp, 'computer-use'), wiring.use(file), wiring.use(processSand));
  const owner = new ComputerUse(driver, wiring.use(toolkit), wiring.use(resources));
  const graphical = process.env.MOKREW_HEADLESS !== '1' && (process.platform === 'linux'
    ? Boolean(process.env.DISPLAY || process.env.WAYLAND_DISPLAY)
    : !process.env.SSH_CONNECTION);
  const unregister = graphical ? wiring.use(dynamicTools).registerSource(owner) : () => {};
  return Object.assign(operationsFor(owner, computerOperations), {
    async close() { unregister(); await driver.close() },
  });
}

export function release(owner: ReturnType<typeof start>) { return owner.close() }
