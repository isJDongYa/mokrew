import { Terminals, terminalOperations } from './terminals.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { terminalToolkit, workspace, context, managedShells } from '@mokrew/contracts/domain';
import { file, processProbe, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
export function start(wiring: Wiring) {
  const owner = new Terminals(wiring.use(terminalToolkit), wiring.use(workspace), wiring.use(file), wiring.use(processSand),
    wiring.use(managedShells), wiring.use(context).context, wiring.use(processProbe).probeCommand);
  return Object.assign(owner, operationsFor(owner, terminalOperations));
}
export function release(owner: Terminals) { return owner.close() }
