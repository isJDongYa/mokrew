const gridTypes = new Set(['default', 'lines', 'linesAndChars', 'snapToChars']);

export function normalizeWordDocumentGrid(value: unknown): { type: string; linePitch?: number; characterSpace?: number } {
  if (!value || typeof value !== 'object') throw new TypeError('DOCX document grid settings must be an object');
  const { type, linePitch, characterSpace } = value as Record<string, unknown>;
  if (typeof type !== 'string' || !gridTypes.has(type)) throw new TypeError('Invalid DOCX document grid type');
  const twips = typeof linePitch === 'number' ? Math.round(linePitch * 20) : 0;
  if (linePitch !== undefined && (!Number.isSafeInteger(twips) || twips <= 0 || twips > 2_147_483_647)) {
    throw new TypeError('DOCX document grid line pitch must fit a positive 32-bit twip value');
  }
  if (characterSpace !== undefined && (typeof characterSpace !== 'number' || !Number.isSafeInteger(characterSpace)
    || characterSpace < -2_147_483_648 || characterSpace > 2_147_483_647)) {
    throw new TypeError('DOCX document grid character space must fit a 32-bit integer');
  }
  return { type, ...(linePitch === undefined ? {} : { linePitch: twips / 20 }),
    ...(typeof characterSpace === 'number' ? { characterSpace } : {}) };
}
