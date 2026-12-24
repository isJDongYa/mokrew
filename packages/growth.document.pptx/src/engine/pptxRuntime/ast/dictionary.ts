// Slide IDs, shape IDs and OPC part paths are authored keys and may shadow Object properties.
export function pptxDictionary<T>(): Record<string, T> {
  const values: Record<string, T> = {};
  Reflect.setPrototypeOf(values, null);
  return values;
}

export { omitUndefined as compactPptxFields } from '@mokrew/contracts/field-values';
