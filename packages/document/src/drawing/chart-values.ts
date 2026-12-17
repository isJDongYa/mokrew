export type Fields = Record<string, unknown>;
export const object = (value: unknown): Fields => value && typeof value === 'object' && !Array.isArray(value) ? value as Fields : {};
export const records = (value: unknown): Fields[] => Array.isArray(value) ? value.map(object) : [];
export const numeric = (value: unknown): number => typeof value === 'number' && Number.isFinite(value) ? value : 0;
export const stringValue = (value: unknown): string => ['number', 'boolean', 'string'].includes(typeof value) ? String(value) : '';
export const solidColor = (value: unknown): string => {
  const properties = object(value);
  const hex = stringValue(value) || stringValue(properties.rgb ?? properties.hex ?? properties.resolved ?? properties.value ?? properties.color);
  return /^#?[0-9A-F]{6}$/i.test(hex) ? '#' + hex.replace(/^#/, '') : '';
};
