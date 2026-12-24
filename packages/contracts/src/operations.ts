export type Operation = (args: Record<string, unknown>, signal: AbortSignal) => unknown;
export type Operations<Owner> = Record<string, (owner: Owner, args: Record<string, unknown>, signal: AbortSignal) => unknown>;

type Bound<Map> = { [Name in keyof Map]: Operation };
function complete<Map extends object>(methods: Map, bound: object): bound is Bound<Map> {
  return Object.keys(methods).every(name => operationAt(bound, name) !== undefined);
}

export function operationsFor<Owner, Map extends Operations<Owner>>(owner: Owner, methods: Map): Bound<Map> {
  const bound = Object.fromEntries(Object.entries(methods).map(([name, method]) => {
    if (typeof method !== 'function') throw new Error('无效的操作 ' + name);
    const operation: Operation = (args, signal) => method(owner, args, signal);
    return [name, operation] as const;
  }));
  if (!complete(methods, bound)) throw new Error('操作未完整绑定');
  return bound;
}

type Endpoint = (...args: unknown[]) => unknown;
function callable(value: unknown): value is Endpoint {
  return typeof value === 'function';
}

/** Dynamic Growth endpoints expose only the own methods of their bound facade. */
export function operationAt(facade: object, name: string): Endpoint | undefined {
  if (!Object.hasOwn(facade, name)) return undefined;
  const method: unknown = Reflect.get(facade, name);
  return callable(method) ? method : undefined;
}
