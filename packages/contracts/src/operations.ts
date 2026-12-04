export type Operation = (args: Record<string, unknown>, signal: AbortSignal) => unknown;
export type Operations<Owner> = Record<string, (owner: Owner, args: Record<string, unknown>, signal: AbortSignal) => unknown>;

export function operationsFor<Owner, Map extends Operations<Owner>>(owner: Owner, methods: Map): { [Name in keyof Map]: Operation } {
  return Object.fromEntries(Object.entries(methods).map(([name, method]) =>
    [name, (args: Record<string, unknown>, signal: AbortSignal) => method(owner, args, signal)])) as { [Name in keyof Map]: Operation };
}
