import { Terminals, terminalOperations } from './terminals.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { terminalToolkit, workspace, context, managedShells } from '@mokrew/contracts/domain';
import { file, interactiveTerminalSand, processProbe, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const processes = { ...wiring.use(processSand), ...wiring.use(interactiveTerminalSand) };
  const owner = new Terminals(wiring.use(terminalToolkit), wiring.use(workspace), wiring.use(file), processes,
    wiring.use(managedShells), wiring.use(context).context, wiring.use(processProbe).probeCommand, store);
  return Object.assign(owner, operationsFor(owner, terminalOperations));
}
export function release(owner: Terminals) { return owner.close() }
