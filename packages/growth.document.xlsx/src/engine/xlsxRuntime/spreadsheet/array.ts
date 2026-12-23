// Array.isArray narrows readonly lists to mutable, untyped arrays. Preserve
// the element type while checking the container at the input boundary.
export function isList(value: unknown): value is readonly unknown[] {
    return Array.isArray(value);
}
