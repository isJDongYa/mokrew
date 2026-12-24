// Array.isArray narrows readonly lists to mutable, untyped arrays. Preserve
// the element type while checking the container at the input boundary.
export function isList<T extends readonly unknown[]>(value: T | undefined | null): value is T;
export function isList(value: unknown): value is readonly unknown[];
export function isList(value: unknown): value is readonly unknown[] {
    return Array.isArray(value);
}
