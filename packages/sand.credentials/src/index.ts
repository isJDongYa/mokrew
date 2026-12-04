import type { ManagedCredentialEnvironment } from '@mokrew/contracts/environment';

export function open(_wiring: unknown, vault: ManagedCredentialEnvironment): ManagedCredentialEnvironment {
  return { get: vault.get.bind(vault), put: vault.put.bind(vault), remove: vault.remove.bind(vault) };
}
