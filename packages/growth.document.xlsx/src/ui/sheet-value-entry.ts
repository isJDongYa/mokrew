// A bare sequence beyond normal decimal display precision may identify a record.
// Do not infer a number from it unless the destination already carries numeric intent.
export function longDigitString(value: string): boolean {
  return /^\d{16,}$/u.test(value);
}

export function numericTarget(kind: unknown, format: unknown): boolean {
  return kind === 'number' || kind === 'date'
    || typeof format === 'string' && format !== '' && format !== '@' && format.toLowerCase() !== 'general';
}
