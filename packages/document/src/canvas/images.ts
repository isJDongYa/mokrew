export async function replacePdfImageUrls<T>(value: T, resolve: (resource: string) => Promise<string>): Promise<T> {
  const requests = new Map<string, Promise<string>>();
  async function visit(item: unknown): Promise<unknown> {
    if (typeof item === 'string' && item.startsWith('echo-resource:')) {
      const resource = item.slice('echo-resource:'.length);
      if (!requests.has(resource)) requests.set(resource, resolve(resource));
      return requests.get(resource);
    }
    if (Array.isArray(item)) return Promise.all(item.map(visit));
    if (item && typeof item === 'object') return Object.fromEntries(await Promise.all(
      Object.entries(item).map(async ([key, entry]: [string, unknown]) => [key, await visit(entry)] as const),
    ));
    return item;
  }
  return await visit(value) as T;
}
