// Slide IDs, shape IDs and OPC part paths are authored keys and may shadow Object properties.
export function pptxDictionary<T>(): Record<string, T> {
  const values: Record<string, T> = {};
  Reflect.setPrototypeOf(values, null);
  return values;
}

// Omit absent fields without losing the types of the remaining properties.
export function compactPptxFields<T extends object>(fields: T): T {
  const result = { ...fields };
  for (const key in result) if (result[key] === undefined) delete result[key];
  return result;
}
