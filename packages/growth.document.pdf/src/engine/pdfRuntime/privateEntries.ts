export function privateValue<T>(entries: Record<string, T> | undefined, key: string): T | undefined {
    return entries && Object.hasOwn(entries, key) ? entries[key] : undefined;
}
