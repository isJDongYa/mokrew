// Private dictionary names changed in Mokrew. Read old names only at the
// documented access sites, never rewrite a source dictionary or signed bytes.
export function legacyPdfKey(key: string): string {
    return key.replace(/^Mokrew/u, 'EchoInk');
}

export function privateValue<T>(entries: Record<string, T> | undefined, key: string): T | undefined {
    if (!entries) return undefined;
    if (Object.hasOwn(entries, key)) return entries[key];
    const legacy = legacyPdfKey(key);
    return Object.hasOwn(entries, legacy) ? entries[legacy] : undefined;
}
